"""Edit the converted title in LibreOffice Impress, save, close, reopen and render."""
import json
import os
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
BEFORE = "워크숍 운영안"
AFTER = "워크숍 결과표"


def log(result, tool, version, **extra):
    (result/"office.json").write_text(json.dumps(dict(application=tool, version=version,
        before=BEFORE, after=AFTER, reopened=True, **extra), ensure_ascii=False, indent=2),
        encoding="utf-8")


def impress(result):
    import uno
    from com.sun.star.beans import PropertyValue
    from com.sun.star.connection import NoConnectException
    from com.sun.star.util import CloseVetoException
    def prop(name,value):
        pair=PropertyValue()
        pair.Name=name
        pair.Value=value
        return pair
    def fileurl(path):
        return uno.systemPathToFileUrl(str(path))
    binary=Path(os.environ["ProgramFiles"])/"LibreOffice/program/soffice.exe"
    profile=(result.parent/".office-test-profile").resolve()
    pipe="pdfdesk_qa_"+str(os.getpid())
    proc=subprocess.Popen([str(binary),"-env:UserInstallation="+fileurl(profile),
        "--norestore","--nofirststartwizard","--nodefault",
        "--accept=pipe,name="+pipe+";urp;StarOffice.ServiceManager"])
    local=uno.getComponentContext()
    resolver=local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver",local)
    doc=desk=None
    try:
        for _ in range(120):
            try:
                ctx=resolver.resolve("uno:pipe,name="+pipe+";urp;StarOffice.ComponentContext")
                break
            except NoConnectException:
                time.sleep(.25)
        else:
            raise RuntimeError("Could not connect to the dedicated Impress instance.")
        desk=ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop",ctx)
        config=ctx.ServiceManager.createInstanceWithContext("com.sun.star.configuration.ConfigurationProvider",ctx)
        # Keep first-launch prompts out of this disposable GUI test profile.
        for node, keys in (("/org.openoffice.Office.Common/Misc",("ShowTipOfTheDay","FirstRun")),
                           ("/org.openoffice.Setup/Product",("WhatsNew","WhatsNewDialog"))):
            settings=config.createInstanceWithArguments("com.sun.star.configuration.ConfigurationUpdateAccess",
                (prop("nodepath",node),))
            for key in keys:
                if settings.hasByName(key):
                    settings.replaceByName(key,False)
            settings.commitChanges()
        def open_deck(path):
            document=desk.loadComponentFromURL(fileurl(path),"_blank",0,())
            assert document and document.supportsService("com.sun.star.presentation.PresentationDocument")
            assert document.DrawPages.Count==2
            document.CurrentController.CurrentPage=document.DrawPages.getByIndex(0)
            return document
        def capture(document, path):
            document.CurrentController.Frame.ContainerWindow.toFront()
            name=Path(uno.fileUrlToSystemPath(document.URL)).stem
            # The UNO launcher sets its own Python home. The capture helper uses
            # the runner's Python and its matching Pillow / Win32 installation.
            child_env={key:value for key,value in os.environ.items()
                       if key.upper() not in {"PYTHONHOME","PYTHONPATH"}}
            subprocess.run(["py","-3.12",str(ROOT/"capture_impress.py"),name,str(path)],
                check=True,timeout=45,env=child_env)
        def textshape(document, phrase):
            slide=document.DrawPages.getByIndex(0)
            matches=[shape for shape in slide if hasattr(shape,"String") and shape.String==phrase]
            assert len(matches)==1, [str(s.String)[:75] for s in slide if hasattr(s,"String")]
            return matches[0]
        def render(document, path):
            document.storeToURL(fileurl(path),(prop("FilterName","impress_pdf_Export"),prop("Overwrite",True)))
        doc=open_deck(result/"editable.pptx")
        render(doc,result/"office-before.pdf")
        capture(doc,result/"impress-window-before.png")
        shape=textshape(doc,BEFORE)
        cursor=shape.createTextCursor()
        cursor.gotoStart(False)
        cursor.gotoEnd(True)
        cursor.setString(AFTER)
        assert shape.String==AFTER
        out=result/"edited-in-office.pptx"
        doc.storeAsURL(fileurl(out),(prop("FilterName","Impress MS PowerPoint 2007 XML"),prop("Overwrite",True)))
        doc.close(True)
        doc=None
        doc=open_deck(out)
        textshape(doc,AFTER)
        render(doc,result/"office-after.pdf")
        capture(doc,result/"impress-window-reopened.png")
        access=config.createInstanceWithArguments("com.sun.star.configuration.ConfigurationAccess",
            (prop("nodepath","/org.openoffice.Setup/Product"),))
        version=str(access.getByName("ooSetupVersionAboutBox"))
        log(result,"LibreOffice Impress",version,slides=doc.DrawPages.Count,visible_editor=True)
    finally:
        if doc is not None:
            try:
                doc.close(True)
            except CloseVetoException:
                pass
        if desk is not None:
            desk.terminate()
        try:
            proc.wait(timeout=20)
        except subprocess.TimeoutExpired:
            proc.terminate()


if __name__=="__main__":
    if sys.platform!="win32":
        raise SystemExit("Windows office verification only")
    impress(ROOT/"results")
