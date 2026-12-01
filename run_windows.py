"""Exercise the released installer and installed application on a dedicated Windows test account."""
import hashlib
import json
import os
import platform
import shutil
import subprocess
import sys
import time
import uuid
from pathlib import Path
from urllib.parse import unquote, urlparse

if sys.platform != "win32":
    raise SystemExit("This test requires Windows.")

import psutil
import win32gui
import win32process
import winreg
from playwright.sync_api import expect, sync_playwright
from pywinauto import Desktop
from pypdf import PdfReader
from pypdf.errors import PdfReadError
from zipfile import BadZipFile, ZipFile

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "results"
OUT.mkdir(exist_ok=True)
SITE = "https://skill-portability-guide.mychoi.chatgpt.site/tools/pdf-desk/"
EXE = "PDF-Desk-1.0.0-Windows-Setup.exe"
EXPECTED = "9890301645ced752f696fa59b58f7e22ef6b69a7e9b1181240f895d3802b3cd9"
FIXTURE = ROOT / "fixtures/workshop.pdf"
PROFILE = Path(os.environ["LOCALAPPDATA"]) / "PDFDesk/WebProfile"
DOWNLOADS = Path(os.environ["TEMP"]) / ("PDFDesk-exports-" + uuid.uuid4().hex)
log = {"os": platform.platform(), "architecture": platform.machine(), "steps": []}


def record(step, **details):
    log["steps"].append({"step": step, **details})
    (OUT / "installer-ui.json").write_text(json.dumps(log, ensure_ascii=False, indent=2), encoding="utf-8")
    print(step, details, flush=True)


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def install(pw):
    staging = Path(os.environ["TEMP"]) / ("PDFDesk-QA-" + str(os.getpid()))
    staging.mkdir()
    with pw.chromium.launch(channel="msedge", headless=False) as browser:
        page = browser.new_page(accept_downloads=True)
        page.goto(SITE, wait_until="domcontentloaded")
        button = page.get_by_role("link", name="Windows 설치 파일 받기", exact=True)
        expect(button).to_be_visible()
        with page.expect_download(timeout=90000) as event:
            button.click()
        downloaded = event.value
        assert downloaded.suggested_filename == EXE
        assert urlparse(downloaded.url).hostname == urlparse(SITE).hostname
        assert not downloaded.failure(), downloaded.failure()
        file = staging / EXE
        downloaded.save_as(file)
        sha = digest(file)
        assert sha == EXPECTED, sha
        record("public Windows download", url=downloaded.url, sha256=sha, bytes=file.stat().st_size,
               edge=browser.version)
    proc = subprocess.run([str(file), "/S"], timeout=120)
    assert proc.returncode == 0, proc.returncode
    key_name = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\PDFDesk"
    for view in (winreg.KEY_WOW64_32KEY, winreg.KEY_WOW64_64KEY):
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_name, 0, winreg.KEY_READ | view)
        except FileNotFoundError:
            continue
        with key:
            version = winreg.QueryValueEx(key, "DisplayVersion")[0]
            exe = Path(winreg.QueryValueEx(key, "DisplayIcon")[0])
        break
    else:
        raise AssertionError("Installer did not register PDF Desk for the current user")
    assert version == "1.0.0" and exe.is_file() and (exe.parent / "Uninstall.exe").is_file()
    shortcut = Path(os.environ["APPDATA"]) / "Microsoft/Windows/Start Menu/Programs/PDF 데스크.lnk"
    assert shortcut.is_file(), shortcut
    record("installed", version=version, launcher_sha256=digest(exe), uninstall_entry=True, start_menu=True)
    return exe


def app_path(page):
    parsed = urlparse(page.url)
    if parsed.scheme == "file":
        return Path(unquote(parsed.path).lstrip("/")).resolve()
    return None


def own_edge_processes():
    wanted = os.path.normcase(str(PROFILE))
    result = set()
    for process in psutil.process_iter(["name", "cmdline"]):
        try:
            if (process.info["name"] or "").lower() != "msedge.exe":
                continue
            for arg in process.info["cmdline"] or []:
                if arg.startswith("--user-data-dir=") and os.path.normcase(arg.split("=",1)[1].strip('"')) == wanted:
                    result.add(process.pid)
                    result.update(p.pid for p in process.children(recursive=True))
                    break
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return result


def save_dialog(target, pids):
    handles = []
    def inspect(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "#32770":
            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
            if pid in pids:
                handles.append(hwnd)
        return True
    win32gui.EnumWindows(inspect, None)
    for hwnd in handles:
        dialog = Desktop(backend="uia").window(handle=hwnd)
        filename = dialog.child_window(auto_id="1001", control_type="Edit")
        save = dialog.child_window(auto_id="1", control_type="Button")
        if filename.exists(timeout=0.1) and save.exists(timeout=0.1):
            edit = filename.wrapper_object()
            edit.set_focus()
            edit.set_edit_text(str(target))
            print("Native Save As filename matches requested path:", edit.get_value() == str(target), flush=True)
            save.wrapper_object().invoke()
            return True
    return False


def export_candidates(target):
    # Chromium may save to Downloads under the suggested name or, under
    # automation, a GUID. Only observe paths for this synthetic test.
    stem = {"saved.pdf": ["workshop-편집", "saved"],
            "editable.pptx": ["saved", "workshop-편집", "editable"]}[target.name]
    names = {target.name, target.name + target.suffix}
    names.update(s + target.suffix for s in stem)
    home = Path.home()
    folders = [OUT, ROOT, FIXTURE.parent, home/"Downloads", home/"Documents", home/"Desktop",
               Path(os.environ["LOCALAPPDATA"])/"Programs/PDF Desk/web"]
    paths = [folder/name for folder in folders for name in names]
    if DOWNLOADS.exists():
        paths.extend(file for file in DOWNLOADS.iterdir()
                     if not file.name.startswith(".") and file.suffix not in {".crdownload", ".tmp"})
    return {file: (file.stat().st_size, file.stat().st_mtime_ns) for file in paths if file.is_file()}


def is_expected_export(path, suffix):
    try:
        if suffix == ".pdf":
            pdf=PdfReader(path, strict=True)
            return len(pdf.pages)==2 and "워크숍 운영안" in pdf.pages[0].extract_text()
        with ZipFile(path) as deck:
            return "ppt/slides/slide2.xml" in deck.namelist() and "ppt/slides/slide3.xml" not in deck.namelist()
    except (OSError, ValueError, EOFError, RuntimeError, PdfReadError, BadZipFile):
        return False


def save_through_ui(page, button, filename, status):
    target = OUT / filename
    assert not target.exists(), target
    observed = []
    before = export_candidates(target)
    page.evaluate("""() => {
      window.pdfDeskObservedDownload = null;
      document.addEventListener('click', event => {
        const link = event.target.closest?.('a[download]');
        if (link) window.pdfDeskObservedDownload = link.download;
      }, {capture:true});
    }""")
    def on_download(download):
        observed.append(download)
    page.on("download", on_download)
    try:
        button.click()
        pids = own_edge_processes()
        selected = False
        actual = target
        limit = time.monotonic() + 90
        while time.monotonic() < limit:
            if observed:
                result = observed.pop(0)
                assert not result.failure(), result.failure()
                result.save_as(target)
                method = "Edge download"
                break
            if not selected:
                selected = save_dialog(target,pids)
            if status in page.locator("#status").inner_text():
                for candidate, stamp in export_candidates(target).items():
                    if before.get(candidate)==stamp or not stamp[0]:
                        continue
                    if is_expected_export(candidate,target.suffix):
                        actual=candidate
                        if candidate!=target:
                            shutil.copyfile(candidate,target)
                        method="Windows Save As" if selected else "file written by Edge"
                        break
                else:
                    page.wait_for_timeout(150)
                    continue
                break
            page.wait_for_timeout(180)
        else:
            record("save diagnostics", clicked_download=page.evaluate("window.pdfDeskObservedDownload"),
                   has_picker=page.evaluate("typeof showSaveFilePicker==='function'"), native_dialog=selected,
                   created=[f.name for f,s in export_candidates(target).items() if before.get(f)!=s])
            page.screenshot(path=str(OUT/("save-error-"+target.suffix[1:]+".png")))
            raise AssertionError(f"Save did not finish: {filename}, " + page.locator("#status").inner_text())
        expect(page.locator("#status")).to_contain_text(status, timeout=60000)
        record("saved through installed app", file=filename, method=method, actual_filename=actual.name,
               clicked_download=page.evaluate("window.pdfDeskObservedDownload"), sha256=digest(target),
               bytes=target.stat().st_size)
    finally:
        page.remove_listener("download", on_download)
    return actual


def open_pdf(page, path, count):
    with page.expect_file_chooser(timeout=15000) as picker:
        page.get_by_role("button", name="PDF 열기", exact=True).click()
    picker.value.set_files(str(path))
    expect(page.locator("#count")).to_have_text(str(count), timeout=45000)
    expect(page.locator("#status")).to_contain_text(f"{count}페이지를 열었습니다", timeout=45000)
    expect(page.locator("#paper")).to_have_attribute("aria-busy","false", timeout=45000)


def test_editor(pw, exe):
    if own_edge_processes():
        raise RuntimeError("The PDF Desk profile is in use. Use a dedicated idle test account.")
    DOWNLOADS.mkdir()
    with pw.chromium.launch_persistent_context(str(PROFILE), channel="msedge", headless=False,
            downloads_path=str(DOWNLOADS),
            accept_downloads=True, viewport={"width":1280, "height":860},
            args=["--no-first-run","--no-default-browser-check","--disable-sync"]) as context:
        subprocess.run([str(exe)], check=True, timeout=30)
        expected = (exe.parent / "web/index.html").resolve()
        deadline = time.monotonic() + 30
        while time.monotonic() < deadline:
            match = [page for page in context.pages if app_path(page) == expected]
            if match:
                break
            context.pages[0].wait_for_timeout(150)
        else:
            raise RuntimeError("The installed launcher did not open its application window.")
        page = match[0]
        expect(page).to_have_title("PDF 데스크")
        record("installed launcher opened Edge app window", installed_page=True)
        original_hash = digest(FIXTURE)
        assert original_hash == "96f61abe65bdd693c570b9624ddab2caf2908ec9babcee6985338ae585c3ef6d"
        open_pdf(page,FIXTURE,4)
        page.screenshot(path=str(OUT/"opened.png"))
        page.get_by_role("button", name="페이지 삭제").click()
        page.locator("#range").fill("2, 4")
        page.locator("#accept").click()
        expect(page.locator("#count")).to_have_text("2")
        expect(page.locator("#status")).to_contain_text("2페이지를 삭제했습니다")
        saved = save_through_ui(page, page.locator("#save"), "saved.pdf","PDF를 내보냈습니다")
        pdf = PdfReader(saved)
        assert len(pdf.pages)==2 and "워크숍 운영안" in pdf.pages[0].extract_text()
        assert not pdf.pages[1].extract_text().strip()
        assert "REMOVE-PAGE" not in "".join(p.extract_text() for p in pdf.pages)
        assert digest(FIXTURE)==original_hash and len(PdfReader(FIXTURE).pages)==4
        open_pdf(page,saved,2)
        page.screenshot(path=str(OUT/"reopened.png"))
        record("deleted and reopened PDF", before=4, removed=[2,4], after=2, original_unchanged=True)
        page.get_by_role("button",name="PPTX 변환").click()
        page.locator("#slide-mode").select_option("editable")
        save_through_ui(page, page.locator("#accept"), "editable.pptx","2장 PPTX를 내보냈습니다")
        expect(page.locator("#status")).to_contain_text("글자 편집 가능 1장")
        page.screenshot(path=str(OUT/"exported.png"))


if __name__ == "__main__":
    with sync_playwright() as driver:
        test_editor(driver, install(driver))
