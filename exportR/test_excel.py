"""Run: python test_excel.py"""
import tempfile
import time
from pathlib import Path

from openpyxl import Workbook

from modules import excel

PATTERNS = {
    "code": {"kw": "Số tờ khai", "regex": None, "files": [r"ToKhai"], "sheets": None},
    "route": {"kw": "Mã phân loại", "regex": r"\d", "files": [r"ToKhai"], "sheets": None},
    "internal": {"kw": "Số quản lý", "regex": None, "files": [r"ToKhai"], "sheets": None, "merged": True},
    "other": {"kw": "NO.", "regex": None, "files": [r"Invoice"], "sheets": None},
}

with tempfile.TemporaryDirectory() as tmp:
    def save(name, route_row=6, sheet2=None):
        """A customs declaration: the fields at the top, thousands of goods lines below."""
        wb = Workbook()
        ws = wb.active
        for row in range(1, 2501):
            for column in range(1, 30):
                ws.cell(row, column, f"goods {row}")
        for row, values in ((4, ["Số tờ khai", None, None, 100000000001]), (route_row, ["Mã phân loại", None, "x", "Vàng 2"]),
                            (87, ["Số quản lý"] + [None] * 14 + ["#300123#"])):
            for column in range(1, 30):
                ws.cell(row, column).value = values[column - 1] if column <= len(values) else None
        ws.merge_cells("P87:S88")  # far to the right, and merged
        if sheet2:
            wb.create_sheet("Second").append(sheet2)
        path = Path(tmp) / name
        wb.save(path)
        return str(path)

    expected = {"code": "100000000001", "route": "2", "internal": "#300123#", "other": None}
    top = save("ToKhai_1.xlsx")
    start = time.perf_counter()
    assert excel.find_values(top, PATTERNS) == expected
    fast = time.perf_counter() - start

    # A field further down is still found, and the first sheet still wins over the second
    deep = save("ToKhai_2.xlsx", route_row=2400, sheet2=["Mã phân loại", "9"])
    start = time.perf_counter()
    assert excel.find_values(deep, PATTERNS) == expected
    whole = time.perf_counter() - start
    assert fast < whole / 4, (fast, whole)

    # Missing on the first sheet: taken from the second
    second = save("ToKhai_3.xlsx", route_row=1, sheet2=["Tên hàng", "7"])
    assert excel.find_values(second, {"name": {"kw": "Tên hàng", "files": None}}) == {"name": "7"}

print("PASS")
