# -*- coding: utf-8 -*-
"""用 pywinauto 驱动 IDR 无人工分析 F:\\desk\\Project1.exe。

启动 Idr.exe <目标>
  → 应答「Use native Knowledge Base?」= 是（原生 kb7.bin，最完整）
  → 等自动分析完成（File→Save Delphi Project 菜单可用，用 win32 菜单状态判定）
  → 菜单触发 Save Delphi Project
  → 轮询 Projects\\ 目录产出 → 结束进程
"""
import os
import sys
import time

import ctypes
from ctypes import wintypes

from pywinauto import Application

IDR_DIR = r"C:\Users\18424\tools\IDR"
IDR_EXE = os.path.join(IDR_DIR, "Idr.exe")
TARGET = r"F:\desk\Project1.exe"
PROJECTS_DIR = os.path.join(IDR_DIR, "Projects")

user32 = ctypes.WinDLL("user32", use_last_error=True)

def log(msg):
    print("[%s] %s" % (time.strftime("%H:%M:%S"), msg), flush=True)

def click_native_kb(app):
    """应答 Use native Knowledge Base? 对话框。"""
    try:
        dlg = app.window(title="Knowledge Base kind selection")
        if dlg.exists(timeout=1):
            dlg.wait("ready", timeout=5)
            log("应答 KB 对话框: Use native KB = Yes")
            dlg["是(&Y)"].click()
            return True
    except Exception as e:
        log("  KB 对话框处理: %s" % type(e).__name__)
    return False

def get_main_window(app):
    for title, cls in (("Interactive Delphi Reconstructor", "TFMain_11011981"),
                       ("Interactive Delphi Reconstructor", None)):
        try:
            w = app.window(title=title, class_name=cls) if cls else app.window(title=title)
            if w.exists(timeout=1):
                return w
        except Exception:
            pass
    # 退化：按类名找
    try:
        w = app.window(class_name="TFMain_11011981")
        if w.exists(timeout=1):
            return w
    except Exception:
        pass
    return None

def menu_state(win, path):
    """通过 pywinauto 的 menu API 取项状态。"""
    try:
        m = win.menu()
        items = m.get_menu_path(path, exact=False)
        last = items[-1]
        state = last.state()
        # MF_GRAYED = 0x2
        return not (state & 0x2)
    except Exception as e:
        log("  menu_state: %s" % type(e).__name__)
        return False

def main():
    if os.path.isdir(PROJECTS_DIR):
        for f in os.listdir(PROJECTS_DIR):
            os.remove(os.path.join(PROJECTS_DIR, f))

    log("启动 IDR ...")
    app = Application(backend="win32").start('"%s" "%s"' % (IDR_EXE, TARGET), work_dir=IDR_DIR)

    # 主窗口（TFMain）
    main_win = None
    deadline = time.time() + 120
    while time.time() < deadline:
        click_native_kb(app)
        main_win = get_main_window(app)
        if main_win:
            break
        time.sleep(2)
    if not main_win:
        log("找不到 IDR 主窗口")
        app.kill()
        sys.exit(2)
    log("主窗口已连接")

    # 等分析完成（菜单 Save Delphi Project 变为可用）
    deadline = time.time() + 600
    ready = False
    while time.time() < deadline:
        click_native_kb(app)
        ready = menu_state(main_win, "File->Save Delphi Project")
        if ready:
            break
        time.sleep(4)
    if not ready:
        log("超时：Save Delphi Project 始终不可用")
        app.kill()
        sys.exit(3)
    log("分析完成，触发 Save Delphi Project ...")

    main_win.menu_select("File -> Save Delphi Project")

    # 等输出
    deadline = time.time() + 900
    seen = 0
    stable_since = None
    while time.time() < deadline:
        if os.path.isdir(PROJECTS_DIR):
            files = os.listdir(PROJECTS_DIR)
            if len(files) != seen:
                seen = len(files)
                stable_since = None
                log("  Projects/ 目前 %d 个文件 ..." % seen)
            elif len(files) > 0:
                if stable_since is None:
                    stable_since = time.time()
                elif time.time() - stable_since > 12:
                    break
        time.sleep(4)

    files = sorted(os.listdir(PROJECTS_DIR)) if os.path.isdir(PROJECTS_DIR) else []
    if not files:
        log("无输出文件")
        app.kill()
        sys.exit(4)
    log("Projects/ 最终 %d 个文件:" % len(files))
    for f in files:
        log("  %-28s %9d bytes" % (f, os.path.getsize(os.path.join(PROJECTS_DIR, f))))

    app.kill()
    log("IDR 进程已结束")

if __name__ == "__main__":
    main()
