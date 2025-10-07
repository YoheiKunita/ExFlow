# engine.py
import yaml, logging
from actions import registry

def run_job(yaml_path, dry_run=False):
    with open(yaml_path, "r", encoding="utf-8") as f:
        cfg = yaml.safe_load(f)

    ctx = {"df": None, "wb": None, "excel_app": None}  # 共有コンテキスト
    use_excel = bool(cfg.get("use_excel_app"))

    if use_excel:
        import xlwings as xw
        ctx["excel_app"] = xw.App(visible=False)

    try:
        for i, step in enumerate(cfg["steps"], 1):
            action = step["action"]
            fn = registry[action]
            logging.info("step %02d: %s | %s", i, action, {k:v for k,v in step.items() if k!="action"})
            if not dry_run: fn(step, ctx)
    finally:
        if ctx.get("excel_app") is not None:
            ctx["excel_app"].quit()
