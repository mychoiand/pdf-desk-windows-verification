"""Capture the visible Impress document window on the disposable Windows runner."""
import ctypes
import sys
import time
from pathlib import Path

import psutil
import win32con
import win32gui
import win32process
from PIL import ImageGrab


def document_windows(stem):
    matches = []

    def visit(hwnd, _):
        title = win32gui.GetWindowText(hwnd)
        if (win32gui.IsWindowVisible(hwnd) and title.startswith(stem)
                and "LibreOffice Impress" in title):
            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
            if psutil.Process(pid).name().lower() == "soffice.bin":
                matches.append(hwnd)
        return True

    win32gui.EnumWindows(visit, None)
    return matches


def shows_slide(frame):
    # The synthetic slide has a full-width dark teal title over a white body.
    sample = frame.convert("RGB").resize((160, 100))
    teal = sum(8 <= r <= 43 and 57 <= g <= 105 and 55 <= b <= 108
               for r, g, b in sample.getdata())
    return frame.width >= 650 and frame.height >= 450 and teal > 200


def capture(stem, target):
    ctypes.windll.user32.SetProcessDPIAware()
    deadline = time.monotonic() + 32
    maximized = None
    while time.monotonic() < deadline:
        for hwnd in document_windows(stem):
            if maximized != hwnd:
                win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
                maximized = hwnd
            frame = ImageGrab.grab(window=hwnd)
            if shows_slide(frame):
                frame.save(target)
                print(f"Captured {win32gui.GetWindowText(hwnd)} {frame.size}", flush=True)
                return
        time.sleep(0.5)
    raise RuntimeError(f"Could not capture the visible slide in the Impress window for {stem}")


if __name__ == "__main__":
    capture(sys.argv[1], Path(sys.argv[2]))
