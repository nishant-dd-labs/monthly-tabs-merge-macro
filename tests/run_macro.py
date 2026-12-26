"""Open a workbook in LibreOffice, run one of its macros, and save a copy.

    /usr/bin/python3 tests/run_macro.py in.xlsm Module.Macro out.xlsx [times] [--stub-api]

LibreOffice stands in for Excel here. --stub-api replaces the Windows API call of the old
macro and its closing message box, which LibreOffice on Linux can't run.
"""

import subprocess
import sys
import tempfile
import time
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue


def prop(name, value):
    item = PropertyValue()
    item.Name, item.Value = name, value
    return item


def connect(profile):
    pipe = f"macro{time.time_ns()}"
    office = subprocess.Popen(
        ["soffice", "--headless", "--norestore", "--nologo",
         f"-env:UserInstallation=file://{profile}", f"--accept=pipe,name={pipe};urp;"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(120):
        try:
            context = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            return office, context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context)
        except Exception:
            time.sleep(0.25)
    office.kill()
    raise RuntimeError("LibreOffice did not start")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    source, macro, target = args[:3]
    times = int(args[3]) if len(args) > 3 else 1
    with tempfile.TemporaryDirectory() as profile:
        office, desktop = connect(profile)
        try:
            document = desktop.loadComponentFromURL(
                Path(source).resolve().as_uri(), "_blank", 0,
                (prop("MacroExecutionMode", 4),))
            library = document.BasicLibraries.getByName("VBAProject")
            module = macro.split(".")[0]
            if "--stub-api" in sys.argv:
                code = library.getByName(module)
                code = "\n".join(
                    "Function GetTickCount() As Long\nEnd Function" if line.startswith("Declare")
                    else line for line in code.splitlines() if "MsgBox" not in line)
                library.replaceByName(module, code)
            script = document.getScriptProvider().getScript(
                f"vnd.sun.star.script:VBAProject.{macro}?language=Basic&location=document")
            for _ in range(times):
                started = time.time()
                script.invoke((), (), ())
                print(f"{macro}: {time.time() - started:.2f} s")
            document.storeToURL(Path(target).resolve().as_uri(),
                                (prop("FilterName", "Calc MS Excel 2007 XML"),))
            document.close(True)
        finally:
            try:
                desktop.terminate()
            except Exception:
                pass
            office.wait(timeout=20)


if __name__ == "__main__":
    main()
