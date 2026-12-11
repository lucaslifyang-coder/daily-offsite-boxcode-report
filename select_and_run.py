# -*- coding: utf-8 -*-
"""Select an Excel file from a dialog and run the existing analysis."""
from pathlib import Path
import shutil
import sys
import traceback


def show_error(title, message):
    try:
        from tkinter import messagebox
        messagebox.showerror(title, message)
    except Exception:
        print(title, message)


def seed_history_csv(output_dir: Path):
    """若输出目录尚无历史汇总，尝试从临时目录旁的汇总文件拷贝一份。"""
    dest = output_dir / "历史汇总.csv"
    if dest.exists():
        return
    candidates = [
        Path(__file__).resolve().parent.parent
        / "每日汇总文件"
        / "异地箱码分析输出"
        / "历史汇总.csv",
        output_dir.parent / "历史汇总.csv",
    ]
    for src in candidates:
        if src.exists():
            shutil.copy2(src, dest)
            print("[历史种子]", src, "->", dest)
            return


def main():
    try:
        import pandas  # noqa: F401
        import numpy  # noqa: F401
        import openpyxl  # noqa: F401
    except Exception as exc:
        show_error("缺少运行库", f"需要 pandas、numpy、openpyxl。\n\n详细信息：{exc}")
        return 1

    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
        root = tk.Tk()
        root.withdraw()
        root.update()

        selected = filedialog.askopenfilename(
            title="选择当天箱码明细 Excel",
            filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")],
        )
        if not selected:
            root.destroy()
            return 0

        source = Path(selected).resolve()
        output_dir = source.parent / "异地箱码分析输出"
        output_dir.mkdir(parents=True, exist_ok=True)
        seed_history_csv(output_dir)

        import yidi_daily
        old_argv = sys.argv[:]
        try:
            sys.argv = ["yidi_daily.py", str(source), "--outdir", str(output_dir)]
            yidi_daily.main()
        finally:
            sys.argv = old_argv

        messagebox.showinfo(
            "处理完成",
            "报表已经生成。请把同一本 Excel 发给领导，先看首页「昨日简报」。\n\n"
            f"源文件：{source.name}\n"
            f"输出位置：{output_dir}\n\n"
            "同一输出目录中的“历史汇总.csv”会继续用于前日/近7日对比。",
        )
        root.destroy()
        return 0
    except Exception as exc:
        detail = "".join(traceback.format_exception_only(type(exc), exc)).strip()
        show_error(
            "处理失败",
            f"{detail}\n\n请确认源表列名与脚本要求一致，并关闭正在打开的输出 Excel。",
        )
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
