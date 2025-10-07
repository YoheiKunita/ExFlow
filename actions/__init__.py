# actions/__init__.py
from .tables import read_table, filter_rows, delete_rows, copy_to_workbook
from .excel_ops import pivot_refresh, save_as, rename_file
registry = {
  "read_table": read_table,
  "filter_rows": filter_rows,
  "delete_rows": delete_rows,
  "copy_to_workbook": copy_to_workbook,
  "pivot_refresh": pivot_refresh,
  "save_as": save_as,
  "rename_file": rename_file,
}
