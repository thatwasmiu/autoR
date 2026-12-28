"""Run: python test_ctu_pages.py (needs Excel). Sheets printed again are taken from the first PDF."""
import tempfile
from pathlib import Path

from openpyxl import Workbook
from PyPDF2 import PdfReader

from modules import ctu
from modules.office import office_app

with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
    file = Path(tmp) / "book.xlsx"
    wb = Workbook()
    wb.remove(wb.active)
    for name in ("Alpha", "Beta", "Numbered"):
        for row in range(1, 6):
            (wb[name] if name in wb.sheetnames else wb.create_sheet(name)).append([f"{name} line {row}", row])
    wb["Numbered"].oddFooter.center.text = "Page &P of &N"
    wb.save(file)

    exported = []
    export = ctu._export
    ctu._export = lambda wb, names, *args: (exported.append(list(names)), export(wb, names, *args))[1]

    configs = [ctu.FULL, "Alpha", "Beta, Alpha", "Numbered", "Missing"]
    jobs = [(config, Path(tmp) / f"{i}.pdf") for i, config in enumerate(configs)]
    with office_app("Excel.Application") as excel:
        results = ctu.print_workbook(excel, file, jobs)

        measurer = ctu._TextMeasurer(excel)
        book = excel.Workbooks.Add()
        font = book.Worksheets(1).Range("A1").Font
        width = measurer.width("Some long text", font)
        measurer.close()
        measurer.excel = None  # a second look at the same text must not ask Excel
        assert width > 20 and measurer.width("Some long text", font) == width
        font.Size = 30
        measurer.excel = excel
        assert measurer.width("Some long text", font) > width * 2  # another font is another width
        measurer.close()
        book.Close(False)

    assert [bool(error) for _, _, error, *_ in results] == [False] * 4 + [True], results
    texts = [[page.extract_text() for page in PdfReader(path).pages] for _, path in jobs[:4]]
    first_words = [[name for text in pages for name in ("Alpha", "Beta", "Numbered") if name in text] for pages in texts]
    assert first_words == [["Alpha", "Beta", "Numbered"], ["Alpha"], ["Beta", "Alpha"], ["Numbered"]], first_words
    assert "Page 3 of 3" in texts[0][2] and "Page 1 of 1" in texts[3][0], texts  # its own page number
    assert exported == [["Alpha", "Beta", "Numbered"], ["Numbered"]], exported

print("PASS")
