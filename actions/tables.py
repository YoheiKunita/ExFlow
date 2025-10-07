# actions/tables.py
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

def read_table(step, ctx):
    path = step["in"]
    if path.lower().endswith(".csv"):
        ctx["df"] = pd.read_csv(path, **step.get("read", {}))
    else:
        ctx["df"] = pd.read_excel(path, **step.get("read", {}))

def filter_rows(step, ctx):
    ctx["df"] = ctx["df"].query(step["where"])

def delete_rows(step, ctx):
    q = step["where"]
    df = ctx["df"]
    mask = df.eval(q) if not q.endswith(")") and any(s in q for s in ["(",")"]) else df.eval(q)
    ctx["df"] = df[~mask].copy()

def copy_to_workbook(step, ctx):
    wb_path = step["template"]
    ws_name = step["sheet"]
    start_cell = step["start_cell"]

    # 値貼り：openpyxlで既存書式を保持しつつ値だけ入れる
    wb = load_workbook(wb_path)
    ws = wb[ws_name]
    df = ctx["df"].reset_index(drop=True)

    r0 = int(''.join(c for c in start_cell if c.isdigit()))
    c0 = sum((ord(ch)-64)*26**i for i,ch in enumerate(reversed(''.join(c for c in start_cell if c.isalpha()))))

    # ヘッダ
    for j, col in enumerate(df.columns, start=c0):
        ws.cell(row=r0-1, column=j, value=col)
    # 本体
    for i in range(len(df)):
        for j, col in enumerate(df.columns, start=c0):
            ws.cell(row=r0+i, column=j, value=df.iat[i, j-c0])

    ctx["wb"] = wb
