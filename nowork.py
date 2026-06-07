"""
nowork.py - 查看今日无任务人员
直接运行即可，无需依赖 PyQt6
"""
import sys
import io
import os

# Windows 控制台强制 UTF-8 输出，避免中文乱码
if sys.stdout and hasattr(sys.stdout, 'buffer'):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

from openpyxl import load_workbook
from datetime import datetime

EXCEL_FILE = os.path.join(os.path.dirname(__file__), "work26.xlsx")


def check_no_task():
    if not os.path.exists(EXCEL_FILE):
        print(f"找不到文件: {EXCEL_FILE}")
        return

    wb = load_workbook(EXCEL_FILE)
    ws = wb.active

    today = datetime.now()
    today_str = f"{today.month}月{today.day}日"
    weekday_names = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"]
    weekday = weekday_names[int(today.strftime("%w"))]

    # 找今天的列
    col_idx = None
    col_header = None
    for c in range(1, ws.max_column + 1):
        val = ws.cell(1, c).value
        if val and today_str in str(val):
            col_idx = c
            col_header = str(val)
            break

    if col_idx is None:
        print(f"未找到今天的日期列：{today_str}（{weekday}）")
        print("当前表头：", [ws.cell(1, c).value for c in range(1, ws.max_column + 1)])
        wb.close()
        return

    no_task = []
    has_task = []
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if not name or not str(name).strip():
            continue
        work = ws.cell(r, col_idx).value
        work_str = str(work).strip() if work else ""
        if work_str:
            has_task.append((str(name).strip(), work_str))
        else:
            no_task.append(str(name).strip())

    wb.close()

    print(f"\n{'='*40}")
    print(f"  {col_header}  人员安排")
    print(f"{'='*40}")

    if no_task:
        print(f"\n【无任务人员】（{len(no_task)} 人）：")
        for n in no_task:
            print(f"   - {n}")
    else:
        print("\n今日所有人员均有任务")

    print(f"\n【有任务人员】（{len(has_task)} 人）：")
    for name, work in has_task:
        print(f"   {name}: {work}")

    print(f"\n{'='*40}\n")


if __name__ == "__main__":
    check_no_task()
    input("按 Enter 键退出...")
