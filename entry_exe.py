# -*- coding: utf-8 -*-
"""求解内核入口薄壳（A 通道，架构设计 §3.5；T28 起 core 文件夹与 PyInstaller 共用）。

职责只有四件事，业务全在 multi_profile：

1. stdout/stderr 行缓冲 + UTF-8——协议行逐行可见，B 壳按行轮询
   --progress-file 边车文件（TApplication.ProcessMessages 的等价物）；
2. 安装 SIGTERM/SIGINT 处理器 → 置 StopFlag（优雅停止，退出码 3）。
   忠实 ButtonstopClick @0x471F34：处理器只做一句置位即返回。
   注意：Windows 下 B 壳主路径是 taskkill /PID n /F（进程级 kill，
   同时覆盖冻结内核的 DFS 内层枚举）；信号路径供 A 通道测试与
   非 Windows 环境使用，两条路径语义一致（整树收缩退出、结果即弃）。
3. 调 multi_profile.main()（multi_profile 侧感知 --out *.json 进入协议模式）；
4. 兜底异常 → 退出码 2；协议模式下补发 @DONE error（multi_profile 自身
   能处理的错误已在内部收口，不会走到这里）。
5. --layout 分支（T23）：透传其余参数给版式引擎 cutter_layout CLI，
   算法路径零改动。用法：
       切割优化V2010二创.exe --layout --in src.xlsx --sheet 优化方案 --out out.xlsx
   版式规范唯一真相源在 cutter_layout.py（豆包引擎原样入库）。

退出码：0 成功 / 2 输入或求解错误 / 3 用户停止（与协议 @DONE 约定一致）。
"""

from __future__ import annotations

import json
import signal
import sys
import traceback


def _install_signal_handlers() -> None:
    """SIGTERM/SIGINT → 置全局停止标志（一句置位即返回，忠实 @0x471F34）。"""
    from solve_progress import STOP_FLAG

    def _handler(signum: int, _frame: object) -> None:
        STOP_FLAG.set()

    for sig in (signal.SIGTERM, signal.SIGINT):
        try:
            signal.signal(sig, _handler)
        except (ValueError, OSError, AttributeError):
            # 非主线程（ValueError）或平台不支持（OSError/AttributeError）：
            # 跳过该信号；kill 主路径不受影响。
            pass


def _usage_panel() -> str:
    """双击友好提示：无参数运行时展示用法并暂停，窗口不再一闪而过。"""
    return "\n".join([
        "",
        "===============================================",
        "  切割优化 V2010 二创 —— 求解程序(命令行工具)",
        "===============================================",
        "",
        "本程序不是双击运行的图形界面,正常使用方式:",
        "",
        "  ① Excel 壳(推荐):在启用宏的工作簿里点「一键优化」按钮,",
        "     由 Excel 自动调用本程序(要求本 exe 与工作簿同目录);",
        "",
        "  ② 命令行:直接传输入表,例如",
        "       切割优化V2010二创.exe 输入.xlsx --mode spec --kerf 5 --out 方案.json",
        "     模式: spec=按规格库选料  fixed=指定来料(--stock 6000 4800)",
        "           variable=长度区间(--min 4000 --max 7000 --step 500)",
        "",
        "  ③ 快捷用法:把格式正确的输入表 .xlsx/.csv 直接拖到本 exe 图标上",
        "     (按默认 spec 模式、锯缝 5 处理,报表打印在窗口内)。",
        "",
        "输入表列名: 型材编号 / 型材名称 / 型材规格 / 切割长度 / 型材数量 /",
        "            切割角度 / 型材颜色 / 来料规格(可选)",
    ])


def _pause_if_interactive() -> None:
    """仅双击(无参数)场景暂停窗口;stdin 不可读(如重定向)时静默跳过。"""
    try:
        input("\n按回车键关闭窗口...")
    except (EOFError, OSError):
        pass


def _run_layout(argv: list) -> int:
    """T23：--layout 分支，透传给版式引擎 CLI（引擎失败报错退出非 0）。

    额外支持 --log <path>（VBA 侧用，替代 cmd.exe 重定向 stderr 的旧方案）：
    如果传了 --log，错误信息除了 stderr 也会追加写入该文件，VBA 可直接读取。
    """
    import os
    import cutter_layout

    # 从参数中提取 --log <path>（不传给 cutter_layout）
    log_path: str | None = None
    forwarded: list = []
    skip_next = False
    for i, a in enumerate(argv):
        if skip_next:
            skip_next = False
            continue
        if a == "--layout":
            continue                                # 本分支入口标记，不转发
        if a == "--log" and i + 1 < len(argv):
            log_path = argv[i + 1]
            skip_next = True
            continue
        forwarded.append(a)

    def _write_log(msg: str) -> None:
        if not log_path:
            return
        try:
            os.makedirs(os.path.dirname(log_path) or ".", exist_ok=True)
            with open(log_path, "w", encoding="utf-8") as f:
                f.write(msg + "\n")
        except OSError:
            pass                                    # 日志写不进 → 静默

    def _err_print(msg: str) -> None:
        """stderr 输出（console=False 下可能无效 → 静默）。"""
        try:
            if sys.stderr is not None:
                print(msg, file=sys.stderr)
        except Exception:
            pass

    try:
        cutter_layout.main(forwarded)
        return 0
    except SystemExit as exc:                       # argparse/引擎的失败退出
        code = exc.code
        if code is None or code == 0:
            return 0
        if isinstance(code, int):
            return code
        err_msg = str(code)
        _err_print(err_msg)                          # 引擎的中文失败原因
        _write_log(err_msg)
        return 2
    except BaseException:                           # noqa: BLE001 —— 兜底收口
        tb = traceback.format_exc()
        _err_print(tb)
        _write_log(tb)
        return 2


def _show_message_box(text: str, title: str = "切割优化 V2010 二创") -> None:
    """console=False 时双击友好提示：用 MessageBoxW 弹窗。

    否则（console=True）会用 stdin/stdout，但我们已切换为无控制台。
    """
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, text, title, 0x40)   # 0x40 = 仅信息图标
    except Exception:
        pass                                                        # 弹窗都弹不出 → 静默


def _print_version() -> int:
    """T26：打印 JSON_VERSION（协议版本门禁，VBA 与测试用）。

    --noconsole 下 PyInstaller 将 sys.stdout 置 None：若调用方（PowerShell/
    测试）传入了标准句柄，则按 fd 1 重挂 stdout 再打印；无从输出时静默。
    """
    from multi_profile import JSON_VERSION
    try:
        if sys.stdout is None:
            sys.stdout = open(1, "w", encoding="utf-8", buffering=1,
                              closefd=False)
    except OSError:
        pass
    try:
        if sys.stdout is not None:
            print(JSON_VERSION, flush=True)
    except (OSError, ValueError):
        pass
    return 0


def _arg_value(flag: str) -> str:
    """取 --flag 后紧跟的参数值；缺失返回空串。"""
    argv = sys.argv[1:]
    for i, a in enumerate(argv):
        if a == flag and i + 1 < len(argv):
            return argv[i + 1]
    return ""


def _preflight_error() -> str:
    """T28：core 文件夹依赖自检。返回中文错误；空串 = 通过。"""
    import os

    core_dir = os.path.dirname(os.path.abspath(__file__))
    missing = []
    try:
        import openpyxl  # noqa: F401 —— 只做可导入性检查
    except Exception:
        missing.append("openpyxl")
    for name in ("multi_profile.py", "cutter_layout.py"):
        if not os.path.exists(os.path.join(core_dir, name)):
            missing.append(name)
    if missing:
        return "内核文件缺失：" + "、".join(missing) + "，请重跑安装脚本"
    return ""


def _emit_preflight_error(msg: str) -> None:
    """B 壳已在等进度：向 --progress-file 写 @DONE error，直接显示中文原因。"""
    progress = _arg_value("--progress-file")
    if progress:
        try:
            line = "@DONE " + json.dumps(
                {"status": "error", "message": msg}, ensure_ascii=False)
            with open(progress, "a", encoding="utf-8") as f:
                f.write("@META {}\n" + line + "\n")
        except OSError:
            pass                                    # 进度文件不可写 → 只保退出码
    try:
        if sys.stderr is not None:
            print(msg, file=sys.stderr, flush=True)
    except Exception:
        pass


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None:
                stream.reconfigure(line_buffering=True, encoding="utf-8")
        except (AttributeError, ValueError):
            pass                                    # 无 reconfigure / None 流 → 跳过
    _install_signal_handlers()
    if "--version" in sys.argv[1:]:                 # T26：协议版本门禁
        return _print_version()
    if len(sys.argv) <= 1:
        # 双击友好模式:只在本程序被直接启动且未带任何参数时生效。
        # B 壳/CLI 调用总是带参数,不走这里,不会因此挂起。
        # console=False 后 stdin/stdout 不可用 → 用 MessageBoxW。
        _show_message_box(_usage_panel())
        return 0
    preflight = _preflight_error()                  # T28：core 依赖自检
    if preflight:
        _emit_preflight_error(preflight)
        return 2
    if "--layout" in sys.argv[1:]:                  # T23：版式引擎分支
        return _run_layout(sys.argv[1:])
    import multi_profile
    try:
        return multi_profile.main()
    except SystemExit:
        raise                                       # argparse 等的退出码原样透传
    except BaseException as exc:                    # noqa: BLE001 —— 兜底收口
        traceback.print_exc()
        if getattr(multi_profile, "PROTOCOL_ACTIVE", False):
            line = "@DONE " + json.dumps(
                {"status": "error", "message": str(exc)}, ensure_ascii=False)
            try:
                if sys.stdout is not None:
                    print(line, flush=True)
            except Exception:                       # noqa: BLE001
                pass                                # stdout 已坏 → 只保退出码
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
