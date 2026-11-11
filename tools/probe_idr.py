# -*- coding: utf-8 -*-
import os, time
from pywinauto import Application
from pywinauto import findwindows

IDR_DIR = r"C:/Users/18424/tools/IDR"
app = Application(backend="win32").start('"%s" "%s"' % (os.path.join(IDR_DIR,"Idr.exe"), r"F:/desk/Project1.exe"), work_dir=IDR_DIR)
time.sleep(8)
try:
    dlg = app.window(title="Knowledge Base kind selection")
    dlg.wait("ready", timeout=10)
    dlg.set_focus()
    dlg.print_control_identifiers(depth=4)
except Exception as e:
    print("dlg probe fail:", repr(e))
app.kill()
