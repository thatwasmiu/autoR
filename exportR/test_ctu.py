"""Run: python test_ctu.py   (needs Microsoft Excel)"""
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image
from PIL import Image as Picture

from modules import ctu, signs
from modules.office import office_app

HQ, RQ = (sign["text"] for sign in signs.DEFAULT_SIGNS)

with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
    tmp = Path(tmp)
    folder = tmp / "shipment"
    folder.mkdir()
    Picture.new("RGB", (100, 100), "red").save(tmp / "sign.png")

    wb = Workbook()
    wb.remove(wb.active)

    def add_sheet(name, *pictures, text="", header="", print_area=None):
        """pictures: (cell, width in pixels). text is where people sign: nothing below it"""
        sheet = wb.create_sheet(name)
        sheet.append([header])
        for row in range(1, 11):
            sheet.append([f"Item {row}", row, row * 2, row * 3])
        sheet.append([text])
        for cell, width in pictures:
            image = Image(tmp / "sign.png")
            image.width = width
            sheet.add_image(image, cell)
        sheet.print_area = print_area

    add_sheet("NoName")                                         # still needs one picture
    add_sheet("NoName1", ("B8", 100))
    add_sheet("Seller0", text=HQ)
    add_sheet("Seller1", ("B8", 100), text=HQ)
    add_sheet("Buyer0", text=RQ)
    add_sheet("Both0", text=f"Between {HQ} and {RQ}")
    add_sheet("Both1", ("B8", 100), text=f"Between {HQ} and {RQ}")
    add_sheet("Both2", ("B8", 100), ("D8", 100), text=f"Between {HQ} and {RQ}")
    add_sheet("Screenshot", ("A12", 900), text=HQ)              # removed before printing, so not a signature
    add_sheet("Outside", ("H20", 100), text=HQ, print_area="A1:D12")  # would not be on the PDF
    add_sheet("Grouped", ("B2", 60), ("B8", 60), text=f"{HQ} / {RQ}")
    add_sheet("Header1", ("B8", 100), text=HQ, header=f"Buyer: {RQ}")  # the buyer does not sign an invoice
    add_sheet("Header0", text=HQ, header=f"Buyer: {RQ}")
    wb.create_sheet("Empty")
    file = folder / f"{ctu.DEFAULT_FILE_KEY} 1.xlsx"
    wb.save(file)
    with office_app("Excel.Application") as excel:
        book = excel.Workbooks.Open(str(file))
        shapes = book.Worksheets("Grouped").Shapes
        shapes.Range([shape.Name for shape in shapes]).Group()
        book.Close(True)

    rows = {}
    names = [name for name in wb.sheetnames if name != "Empty"]
    summary = ctu.run_ctu_batch(
        [folder], print_configs=[ctu.FULL, "Missing", "Seller0, Both1", *names],
        row_callback=lambda excel_path, pdf, status, pages, config: rows.update({config: status}))

warning = lambda config: [line for line in rows[config].split("\n") if ctu.NO_PICTURE in line]
short = {"NoName": "0/1", "Seller0": "0/1", "Buyer0": "0/1", "Both0": "0/2", "Both1": "1/2", "Screenshot": "0/1", "Outside": "0/1", "Header0": "0/1"}
for name in names:
    wanted = [f"⚠️ {ctu.NO_PICTURE}: {name} ({short[name]})"] if name in short else []
    assert warning(name) == wanted, (name, rows[name])
assert warning("Seller0, Both1") == [f"⚠️ {ctu.NO_PICTURE}: Seller0 (0/1), Both1 (1/2)"], rows
assert warning(ctu.FULL) == [f"⚠️ {ctu.NO_PICTURE}: " + ", ".join(f"{n} ({c})" for n, c in short.items())], rows
assert rows["Missing"].startswith("❌") and not warning("Missing"), rows
assert "Đã bỏ 1 ảnh" in rows[ctu.FULL], rows  # the older warning is still there
assert ctu.NO_PICTURE.lower() in summary.lower() and "1 file" in summary, summary
print("PASS")
