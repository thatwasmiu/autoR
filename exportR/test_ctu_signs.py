"""Run: python test_ctu_signs.py   (needs Microsoft Excel)"""
import os
import tempfile
from pathlib import Path

tmp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
os.environ["LOCALAPPDATA"] = tmp.name  # must be set before modules.settings is imported

from openpyxl import Workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment
from PIL import Image as Picture, ImageDraw

from modules import ctu, signs

# The stored copy is cropped and its white paper is see-through; the user's file is left alone
scan = Picture.new("RGB", (600, 400), "white")
ImageDraw.Draw(scan).ellipse((100, 100, 300, 300), outline=(20, 60, 200), width=12)
source = Path(tmp.name) / "scan.jpg"
scan.save(source, quality=95)
before = source.read_bytes()
stored = signs.import_image(source)
image = Picture.open(stored)
assert source.read_bytes() == before and Path(stored).parent == signs.SIGN_DIR
assert image.mode == "RGBA" and abs(image.width - 201) < 8 and abs(image.height - 201) < 8, image.size
assert image.getpixel((100, 100))[3] == 0 and image.getpixel((100, 5))[3] == 255
for bad in (Path(tmp.name) / "blank.png", Path(tmp.name) / "text.png"):
    Picture.new("RGB", (50, 50), "white").save(bad) if bad.name == "blank.png" else bad.write_text("no")
    try:
        signs.import_image(bad)
        assert False, bad
    except ValueError as e:
        assert str(e)
assert [s["text"] for s in signs.DEFAULT_SIGNS] == [
    "HQ TELECOM SINGAPORE PTE. LTD", "RQ TECHNOLOGY ELECTRONICS VIET NAM COMPANY LIMITED"]

HQ, RQ = (s["text"] for s in signs.DEFAULT_SIGNS)
folder = Path(tmp.name) / "shipment"
folder.mkdir()
wb = Workbook()
wb.remove(wb.active)


def add_sheet(name, hq_foot=None, rq_foot=None, signed=None, print_area=None):
    """Both names are always in the header with an address below, like on an invoice."""
    sheet = wb.create_sheet(name)
    for column in "ABCDEF":
        sheet.column_dimensions[column].width = 18
    sheet["A1"], sheet["A2"], sheet["A3"] = f"Seller: {HQ}.", "1 Some Road, Singapore", "Tel: 1"
    sheet["A4"], sheet["A5"], sheet["A6"] = f"Buyer: {RQ}", "Thai Nguyen", "Tel: 2"
    for row in range(8, 16):
        for column in range(1, 7):
            sheet.cell(row, column, row * column)
    if hq_foot:
        sheet["A18"] = hq_foot
    if rq_foot:
        sheet.merge_cells("D18:F18")
        sheet["D18"] = rq_foot
        sheet["D18"].alignment = Alignment(horizontal="center")
    if signed:
        sheet.add_image(Image(source), signed)
        sheet._images[0].width, sheet._images[0].height = 100, 70
    sheet.print_area = print_area


add_sheet("Contract", HQ, "RQ Technology Electronics VIETNAM\nCompany Limited")  # other spacing and case
add_sheet("Invoice", HQ, print_area="A1:F18")
add_sheet("HeaderOnly")
add_sheet("Zoomed", None, RQ)
# Zoomed and behind the workbook that measures the clipped text in C8, Excel says a
# picture just below row 18 starts in row 18
wb["Zoomed"]["B18"], wb["Zoomed"]["C8"] = HQ, "A long text that the next cell cuts off"
wb["Zoomed"].sheet_view.zoomScale = 85
for row in range(1, 19):
    wb["Zoomed"].row_dimensions[row].height = 13.8
add_sheet("Pasted", HQ, signed="A19")  # a screenshot where the signature should be: removed, then signed
wb["Pasted"]._images[0].width = 700
add_sheet("SellerSigned", HQ, RQ, signed="A19")  # only the other one is missing
add_sheet("BuyerSigned", HQ, RQ, signed="E19")
file = folder / f"{ctu.DEFAULT_FILE_KEY}.xlsx"
wb.save(file)
original = file.read_bytes()

placed = {}
add_signs = ctu._add_signs


def spy(sheet, *args):
    result = add_signs(sheet, *args)
    placed[sheet.Name] = [(s.TopLeftCell.Row, s.TopLeftCell.Column, round(s.Width), s.Left, s.Top) for s in sheet.Shapes]
    placed[sheet.Name + " area"] = sheet.PageSetup.PrintArea
    return result


ctu._add_signs = spy


def run(chosen):
    rows = {}
    summary = ctu.run_ctu_batch(
        [folder], print_configs=["Contract", "Invoice", "HeaderOnly", "Zoomed", "Pasted", "SellerSigned", "BuyerSigned"], signs=chosen,
        row_callback=lambda excel_path, pdf, status, pages, config: rows.update({config: (status, pdf)}))
    return rows, summary


both = [{"text": HQ, "image": stored, "width": 7}, {"text": RQ, "image": stored, "width": 5}]
rows, summary = run(both)
assert rows["Contract"][0] == f"OK Page: 1\n⚠️ {ctu.SIGN_ADDED}: Contract (+2) — kiểm tra lại", rows
assert rows["Invoice"][0] == f"OK Page: 1\n⚠️ {ctu.SIGN_ADDED}: Invoice (+1) — kiểm tra lại", rows
assert rows["HeaderOnly"][0] == f"OK Page: 1\n⚠️ {ctu.NO_PICTURE}: HeaderOnly (0/1)", rows
assert rows["Zoomed"][0] == f"OK Page: 1\n⚠️ {ctu.SIGN_ADDED}: Zoomed (+2) — kiểm tra lại", rows
assert rows["Pasted"][0] == (f"OK Page: 1\n⚠️ Đã bỏ 1 ảnh (Pasted) — kiểm tra lại\n"
                             f"⚠️ {ctu.SIGN_ADDED}: Pasted (+1) — kiểm tra lại"), rows
assert [p[:3] for p in placed["Pasted"]] == [(19, 1, 198)], placed
for name, column in (("SellerSigned", 4), ("BuyerSigned", 1)):
    assert rows[name][0] == f"OK Page: 1\n⚠️ {ctu.SIGN_ADDED}: {name} (+1) — kiểm tra lại", rows
    assert len(placed[name]) == 2 and placed[name][1][:2] == (19, column), (name, placed[name])
(row1, col1, width1, *_), (row2, col2, width2, left2, _) = placed["Contract"]
assert (row1, col1, width1) == (19, 1, 198) and row2 == 19 and col2 >= 4 and width2 == 142, placed
assert len(placed["Invoice"]) == 1 and placed["Invoice"][0][0] == 19 and not placed["HeaderOnly"], placed
assert int(placed["Invoice area"].rsplit("$", 1)[1]) > 20, placed  # the page grew to show the stamp
assert ctu.SIGN_ADDED.lower() in summary.lower() and ctu.NO_PICTURE.lower() in summary.lower(), summary
assert file.read_bytes() == original, "the user's Excel file must not change"

# Picture not chosen or gone: only warn. Without any text one picture is still needed
for need, chosen in ((1, [{"text": HQ, "image": "", "width": 7}]), (1, [{"text": HQ, "image": tmp.name + "/gone.png", "width": 7}])):
    assert run(chosen)[0]["Contract"][0] == f"OK Page: 1\n⚠️ {ctu.NO_PICTURE}: Contract (0/{need})", chosen
assert run([{"text": " . ", "image": stored, "width": 7}])[0]["Contract"][0] == f"OK Page: 1\n⚠️ {ctu.NO_PICTURE}: Contract (0/1)"
print("PASS")
