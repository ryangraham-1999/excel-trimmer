#!/usr/bin/env python3
"""Load VBA-mode .bas modules into a LibreOffice document and call one function.

usage: lo_run.py <workdir> <function-name> <module.bas>...
Prints the function's return value. Same method as the trimmer's SB.3 probe.
"""
import os, re, subprocess, sys, time
import uno
from com.sun.star.beans import PropertyValue

work, func, mods = sys.argv[1], sys.argv[2], sys.argv[3:]
PORT = 2099

def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p

prof = "file://" + os.path.join(work, "profile")
proc = subprocess.Popen(["timeout", "300", "soffice", "--headless", "--invisible", "--norestore",
                         "-env:UserInstallation=" + prof,
                         "--accept=socket,host=localhost,port=%d;urp;" % PORT],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
ctx = None
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = resolver.resolve("uno:socket,host=localhost,port=%d;urp;StarOffice.ComponentContext" % PORT)
        break
    except Exception:
        time.sleep(1)
if ctx is None:
    print("BOARDS FAIL: LibreOffice did not start"); sys.exit(2)
desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, (pv("Hidden", True),))
try:
    doc.VBACompatibilityMode = True
except Exception:
    pass
bl = doc.BasicLibraries
if not bl.hasByName("Standard"):
    bl.createLibrary("Standard")
bl.loadLibrary("Standard")
lib = bl.getByName("Standard")
def load(path):
    return open(path, encoding="ascii", newline="").read().replace("\r\n", "\n")

def merged(arg):
    """A+B+C: one module whose text is A then B then C (extra Option/Attribute lines dropped)."""
    out = []
    for i, path in enumerate(arg.split("+")):
        keep = [l for l in load(path).split("\n") if not l.startswith("Attribute ")
                and not (i > 0 and l.startswith("Option "))]
        out.append("\n".join(keep))
    return "\n".join(out)

names = []
for path in mods:
    first = path.split("+")[0]
    src = merged(path)
    src = "\n".join(l for l in src.split("\n") if not l.startswith("Attribute "))
    # LibreOffice cannot compile a Type member called Name (Excel VBA can): test copy only.
    src = re.sub(r"^(\s*)Name As String", r"\1CarName As String", src, flags=re.M)
    src = re.sub(r"\.Name\b", ".CarName", src)
    name = os.path.splitext(os.path.basename(first))[0]
    names.append((name, src))
    lib.insertByName(name, "Option VBASupport 1\n" + src)
ods = os.path.join(work, "t.ods")
doc.storeToURL("file://" + ods, (pv("FilterName", "calc8"),))
doc.close(True)
doc = desktop.loadComponentFromURL("file://" + ods, "_blank", 0,
                                   (pv("Hidden", True), pv("MacroExecutionMode", 4)))
mod = [n for n, src in names if "Function " + func in src or "Sub " + func in src][0]
script = doc.getScriptProvider().getScript(
    "vnd.sun.star.script:Standard.%s.%s?language=Basic&location=document" % (mod, func))
res = script.invoke((), (), ())[0]
print(res)
doc.close(True)
try:
    desktop.terminate()
except Exception:
    pass
proc.kill()
