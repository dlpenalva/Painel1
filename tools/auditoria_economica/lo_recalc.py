"""Recalcula um .xlsx no LibreOffice (headless, UNO) e salva por cima. Uso: python3 lo_recalc.py arq.xlsx [...]"""
import os, sys, time, subprocess, uno
from com.sun.star.beans import PropertyValue

def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p

def conectar():
    local = uno.getComponentContext()
    res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(60):
        try:
            return res.resolve("uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext")
        except Exception:
            time.sleep(0.5)
    raise RuntimeError("soffice não respondeu")

def main(arquivos):
    proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore", "--nologo",
        "-env:UserInstallation=file:///tmp/lo_audit_profile",
        "--accept=socket,host=localhost,port=2002;urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        ctx = conectar()
        desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        for a in arquivos:
            url = uno.systemPathToFileUrl(os.path.abspath(a))
            doc = desk.loadComponentFromURL(url, "_blank", 0, (pv("Hidden", True),))
            doc.calculateAll()
            doc.storeToURL(url, (pv("FilterName", "Calc MS Excel 2007 XML"),))
            doc.close(True)
    finally:
        proc.terminate(); proc.wait(timeout=30)

if __name__ == "__main__":
    main(sys.argv[1:])
