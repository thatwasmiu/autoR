"""Run: python test_daily_locked.py"""
import msvcrt
import os
import tempfile
import threading
from pathlib import Path

from openpyxl import Workbook

from daily_invoice import get_data

with tempfile.TemporaryDirectory() as tmp:
    folder = Path(tmp) / "5. NVL-1-T1 -HK1-26-GC-TRUCK"
    folder.mkdir()

    wb = Workbook()
    wb.active.append(["Số tờ khai", "100000000001"])
    declaration = folder / "ToKhaiHQ7N_QDTQ_100000000001.xlsx"
    wb.save(declaration)

    wb = Workbook()
    wb.active.title = "INVForm"
    wb.active.append(["NO.", "HK1-26"])
    wb.save(folder / "合同_发票_箱单_I1_HK1-26.xlsx")

    def lock():
        f = open(declaration, "r+b")
        msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, os.path.getsize(declaration))
        return f

    # A short lock (OneDrive syncing) must not lose the shipment
    held = lock()
    threading.Timer(1.5, held.close).start()
    problems = []
    assert get_data(folder, problems)["declareCode"] == "100000000001", problems
    assert not problems

    # A lasting lock must be reported with its reason
    held = lock()
    problems = []
    assert get_data(folder, problems)["declareCode"] is None
    held.close()
    assert len(problems) == 1 and "OneDrive" in problems[0], problems

print("PASS")
