# -*- coding: utf-8 -*-
"""PyInstaller 打包入口薄壳（A 通道，架构设计 §3.5）。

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


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(line_buffering=True, encoding="utf-8")
        except (AttributeError, ValueError):
            pass                                    # 无 reconfigure 的流 → 跳过
    _install_signal_handlers()
    if len(sys.argv) <= 1:
        # 双击友好模式:只在本程序被直接启动且未带任何参数时生效。
        # B 壳/CLI 调用总是带参数,不走这里,不会因此挂起。
        print(_usage_panel(), flush=True)
        _pause_if_interactive()
        return 0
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
                print(line, flush=True)
            except Exception:                       # noqa: BLE001
                pass                                # stdout 已坏 → 只保退出码
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
