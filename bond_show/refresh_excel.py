# -*- coding: utf-8 -*-
"""
刷新并保存原始 Wind 数据工作簿，但不关闭 Excel / 不关闭工作簿。

原 bat 用 GetActiveObject 抓"当前 Excel 实例"，若桌面开着别的 Excel
（如 贷款测算.xlsx）会抓错实例 → WB_NOT_OPEN → 数据没刷新。

本脚本：
1. 先尝试连现有 Excel 实例，找 2026_ori_data_new 工作簿；找到就刷新+保存，保持打开。
2. 找不到就用 DispatchEx 新开实例，按完整路径打开、刷新外部链接、保存，保持打开。
3. 全程 DisplayAlerts=False、无人值守。保存后直接返回，由 bat 继续执行预测链。

成功打印 SAVED；失败打印 SAVE_FAILED 并以非 0 退出。
"""
from __future__ import annotations

import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "data_ori" / "2026_ori_data_new.xlsx"
TARGET = "2026_ori_data_new"

try:
    import pythoncom
    import win32com.client as win32
except ImportError as e:
    print("SAVE_FAILED pywin32 not available: " + str(e))
    sys.exit(1)


def find_and_save(xl, existing: bool) -> bool:
    """在当前 Excel 实例里找目标工作簿，找到则刷新保存（不关闭）。"""
    wb = None
    for w in xl.Workbooks:
        if TARGET.lower() in w.Name.lower():
            wb = w
            break
    if wb is None:
        return False
    xl.DisplayAlerts = False
    try:
        wb.RefreshAll()
        try:
            xl.CalculateUntilAsyncQueriesDone()
        except Exception:
            pass
        time.sleep(3)
        wb.Save()                      # 只保存，不 Close
        print("SAVED (existing instance, workbook left open)" if existing
              else "SAVED (new instance, workbook left open)")
        return True
    except Exception as e:
        print("SAVE_FAILED on refresh: " + str(e)[:200])
        return False


def main() -> int:
    if not XLSX.exists():
        print("SAVE_FAILED file not found: " + str(XLSX))
        return 1

    pythoncom.CoInitialize()
    try:
        # 1) 尝试连现有实例（用户桌面上开着的 Excel）
        xl = None
        try:
            xl = win32.Dispatch("Excel.Application")
        except Exception:
            xl = None
        if xl is not None:
            if find_and_save(xl, existing=True):
                return 0

        # 2) 现有实例里没有目标文件 → 直接用该实例按完整路径打开（避免 DispatchEx 挂起）
        if xl is None:
            xl = win32.Dispatch("Excel.Application")
        xl.Visible = True
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(str(XLSX), UpdateLinks=3)
        wb.RefreshAll()
        try:
            xl.CalculateUntilAsyncQueriesDone()
        except Exception:
            pass
        time.sleep(3)
        wb.Save()                      # 只保存，不 Close、不 Quit
        print("SAVED (opened full path, workbook left open)")
        return 0
    except Exception as e:
        print("SAVE_FAILED " + type(e).__name__ + ": " + str(e)[:200])
        return 1
    finally:
        # 不 CoUninitialize 也不 Quit：保持 Excel 与工作簿打开，交还给用户。
        pass


if __name__ == "__main__":
    sys.exit(main())
