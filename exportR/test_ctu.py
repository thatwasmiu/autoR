"""Run: python test_ctu.py   (needs Microsoft Excel)"""
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image
from PIL import Image as Picture

from modules import ctu
from modules.office import office_app

with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
    tmp = Path(tmp)
    folder = tmp / "shipment"
    folder.mkdir()
    Picture.new("RGB", (100, 100), "red").save(tmp / "sign.png")

    wb = Workbook()
    wb.remove(wb.active)

    def add_sheet(name, *pictures, print_area=None):
        """pictures: (cell, width in pixels)"""
        sheet = wb.create_sheet(name)
        for row in range(1, 11):
            sheet.append([f"Item {row}", row, row * 2, row * 3])
        for cell, width in pictures:
            image = Image(tmp / "sign.png")
            image.width = width
            sheet.add_image(image, cell)
        sheet.print_area = print_area

    add_sheet("Signed", ("B8", 100))
    add_sheet("Unsigned")
    add_sheet("Screenshot", ("A12", 900))                       # removed before printing, so not a signature
    add_sheet("Both", ("A12", 900), ("B8", 100))
    add_sheet("Outside", ("H20", 100), print_area="A1:D10")     # would not be on the PDF
    add_sheet("Grouped", ("B2", 60), ("B8", 60))
    wb.create_sheet("Empty")                                    # nothing to sign
    file = folder / f"{ctu.DEFAULT_FILE_KEY} 1.xlsx"
    wb.save(file)
    with office_app("Excel.Application") as excel:
        book = excel.Workbooks.Open(str(file))
        shapes = book.Worksheets("Grouped").Shapes
        shapes.Range([shape.Name for shape in shapes]).Group()
        book.Close(True)

    rows = {}
    summary = ctu.run_ctu_batch(
        [folder], print_configs=[ctu.FULL, "Signed", "Unsigned", "Unsigned, Signed", "Empty, Signed", "Missing"],
        row_callback=lambda excel_path, pdf, status, pages, config: rows.update({config: status}))

warning = lambda config: [line for line in rows[config].split("\n") if ctu.NO_PICTURE in line]
assert rows["Signed"] == "OK Page: 1", rows
assert warning("Unsigned") == [f"⚠️ {ctu.NO_PICTURE}: Unsigned"], rows
assert warning("Unsigned, Signed") == [f"⚠️ {ctu.NO_PICTURE}: Unsigned"], rows
assert not warning("Empty, Signed") and rows["Missing"].startswith("❌") and not warning("Missing"), rows
assert warning(ctu.FULL) == [f"⚠️ {ctu.NO_PICTURE}: Unsigned, Screenshot, Outside"], rows
assert "Đã bỏ 2 ảnh" in rows[ctu.FULL], rows  # the older warning is still there
assert ctu.NO_PICTURE.lower() in summary.lower() and "1 file" in summary, summary
print("PASS")
