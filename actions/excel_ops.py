# actions/excel_ops.py
import shutil, os
from openpyxl import Workbook

def pivot_refresh(step, ctx):
    app = ctx.get("excel_app")
    if app is None: raise RuntimeError("use_excel_app: true が必要です")
    # 直前の copy_to_workbook で ctx["wb"] が openpyxl Book → 一旦保存してからxlwingsで開き直す
    tmp = "_tmp_pivot.xlsx"
    ctx["wb"].save(tmp)
    import xlwings as xw
    wb = xw.Book(tmp)
    # すべてのPivotCachesを更新
    for pc in wb.api.PivotCaches(): pc.Refresh()
    wb.save(tmp)
    wb.close()
    # 読み直してctxへ戻す（以後のsave_asで使う）
    from openpyxl import load_workbook
    ctx["wb"] = load_workbook(tmp)

def save_as(step, ctx):
    out = step["out"]
    os.makedirs(os.path.dirname(out), exist_ok=True)
    (ctx["wb"] or Workbook()).save(out)

def rename_file(step, ctx):
    shutil.move(step["src"], step["dst"])
