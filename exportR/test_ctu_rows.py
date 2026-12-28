"""Run: python test_ctu_rows.py (needs Excel). Rows too short for their wrapped text grow."""
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment
from PIL import Image as Picture
from PyPDF2 import PdfReader

from modules import ctu
from modules.office import office_app

with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
    file = Path(tmp) / "book.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.column_dimensions["B"].width = 40
    for row, (name, height) in enumerate((("Short", 15), ("Tall", 150), ("Hidden", 15), ("Plain", 40)), 1):
        ws.cell(row, 1, row)
        text = name if name == "Plain" else f"{name} " + "Appearance parts outer shell injection molding " * 3 + f"END{name}"
        ws.cell(row, 2, text).alignment = Alignment(wrap_text=name != "Plain", vertical="center")
        ws.row_dimensions[row].height = height
    ws.row_dimensions[3].hidden = True
    Picture.new("RGB", (60, 60), "red").save(Path(tmp) / "sign.png")
    ws.add_image(Image(Path(tmp) / "sign.png"), "A7")
    wb.save(file)

    seen = {}
    fit = ctu._fit_one_page

    def spy(sheet):
        seen["heights"] = [round(sheet.Rows(r).RowHeight) for r in range(1, 5)]
        seen["picture"] = sheet.Shapes(1).TopLeftCell.Row
        fit(sheet)

    ctu._fit_one_page = spy
    pdf = Path(tmp) / "out.pdf"
    with office_app("Excel.Application") as excel:
        result = ctu.print_workbook(excel, file, [(ctu.FULL, pdf)])
    assert result[0][2] is None, result
    short, tall, hidden, plain = seen["heights"]
    assert short > 40 and (tall, hidden, plain) == (150, 0, 40), seen
    assert seen["picture"] == 7, seen  # the signature moves down with its row
    text = PdfReader(pdf).pages[0].extract_text()
    assert "ENDShort" in text and "ENDTall" in text and "ENDHidden" not in text, text

print("PASS")
