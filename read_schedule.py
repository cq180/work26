# -*- coding: utf-8 -*-
"""Work26 排班表读取脚本 - 无乱码版本"""
import sys
import io

# 修复控制台编码
if sys.platform == 'win32':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

import openpyxl
from openpyxl import load_workbook

def read_schedule():
    """读取排班表"""
    wb = load_workbook(r'E:\ProjectAI\work26\work26.xlsx', data_only=True)
    s = wb.active
    
    print("=== 人名池 ===")
    names = []
    for r in range(2, 20):
        name = s.cell(r, 1).value
        if name:
            names.append((r, name))
            print(f"  {name}")
    
    print(f"\n共 {len(names)} 人")
    return names

def read_day(date_col, date_label):
    """读取某一天的任务"""
    wb = load_workbook(r'E:\ProjectAI\work26\work26.xlsx', data_only=True)
    s = wb.active
    
    print(f"\n=== {date_label} ===")
    tasks = []
    for r in range(2, 20):
        name = s.cell(r, 1).value
        task = s.cell(r, date_col).value
        if name and task:
            tasks.append((name, task))
            print(f"  {name}: {task}")
    
    if not tasks:
        print("  (无安排)")
    return tasks

def write_task(row, date_col, task):
    """写入任务"""
    wb = load_workbook(r'E:\ProjectAI\work26\work26.xlsx')
    s = wb.active
    s.cell(row, date_col, task)
    wb.save(r'E:\ProjectAI\work26\work26.xlsx')
    print(f"已写入: 行{row}, 列{date_col}")

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--read", action="store_true", help="读取所有人名")
    parser.add_argument("--day", type=str, help="读取某天安排, 例如 5月12日")
    parser.add_argument("--col", type=int, help="日期列号")
    args = parser.parse_args()
    
    if args.read:
        read_schedule()
    elif args.day:
        # 解析日期获取列号
        # 5月12日 = 第43列 (从第1列开始算, B列是第2列, C列是第3列... 5月12日在第22列 AB22 对应列43)
        # 简单起见用 --col 参数
        pass
    elif args.col:
        date_label = f"第{args.col}列"
        read_day(args.col, date_label)
    else:
        read_schedule()
        print("\n用 --col N 读取第N列")