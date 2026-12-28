import io
import os
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

from .files import retry_locked

# Tờ khai có hàng nghìn dòng hàng hoá, nhưng các ô cần tìm đều nằm trong ~90 dòng đầu
TOP_ROWS = 200


def find_values(filename, patterns):
    # Opening is slow, and makes OneDrive download online-only files: skip
    # files whose name matches no pattern.
    base = os.path.splitext(os.path.basename(filename))[0]
    wanted = {
        k: {**cfg, "kw": cfg.get("kw", "").lower(),
            "regex": re.compile(cfg["regex"], re.IGNORECASE) if cfg.get("regex") else None}
        for k, cfg in patterns.items()
        if cfg.get("files") is None
        or any(re.search(p, base, re.IGNORECASE) for p in cfg["files"])
    }
    results = {k: None for k in patterns}
    if not wanted:
        return results

    # Read in one go: OneDrive may lock the file for a moment while syncing
    data = retry_locked(Path(filename).read_bytes)

    # Only trust the top of the first sheet if it has everything: a value further
    # down on it comes before one on the next sheet.
    found = _search(*_read_top(data), wanted)
    if len(found) < len(wanted):
        found = {}
        for ws in load_workbook(io.BytesIO(data), data_only=True).worksheets:
            missing = {k: cfg for k, cfg in wanted.items() if k not in found}
            if not missing:
                break
            rows = list(ws.iter_rows(min_row=1, min_col=1, values_only=True))
            found.update(_search(ws.title, rows, [r.bounds for r in ws.merged_cells.ranges], missing))
    results.update(found)
    return results


def _read_top(data):
    """(name, first rows, merged ranges) of the first sheet, without reading the rest."""
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    try:
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(min_row=1, max_row=TOP_ROWS, min_col=1, values_only=True))
        # openpyxl does not give merged ranges in read-only mode
        with ws._get_source() as source:
            refs = re.findall(rb'mergeCell [^>]*ref="([A-Z0-9:]+)"', source.read())
        return ws.title, rows, [range_boundaries(ref.decode()) for ref in refs]
    finally:
        wb.close()


def _search(sheet_name, rows, merged_ranges, wanted):
    """{key: value} found on one sheet: the first value to the right of the keyword."""
    def value_at(row, col):
        values = rows[row - 1] if row <= len(rows) else ()
        return values[col - 1] if col <= len(values) else None

    # A merged cell only stores its value on the top-left (anchor) cell;
    # every other cell in the range reads back as None from openpyxl.
    # Map every coordinate in each merged range to that range's value so
    # the column scan below can't land on a "None" cell inside a merge
    # and skip past the real value.
    merged_lookup = {}
    if any(cfg.get("merged") for cfg in wanted.values()):
        for min_col, min_row, max_col, max_row in merged_ranges:
            anchor_value = value_at(min_row, min_col)
            if anchor_value is None:
                continue
            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):
                    merged_lookup[(r, c)] = anchor_value

    texts = [(r, c, str(value).lower())
             for r, row in enumerate(rows, 1) for c, value in enumerate(row, 1) if value]

    def find(cfg):
        merged = cfg.get("merged")
        for r, c, text in texts:
            if cfg["kw"] not in text:
                continue
            for col in range(c + 1, c + (30 if merged else 8)):
                val = value_at(r, col)
                if val is None and merged:
                    val = merged_lookup.get((r, col))
                if not val:
                    continue
                if not cfg["regex"]:
                    return str(val).strip()
                m = cfg["regex"].search(str(val))
                if m:
                    return m.group(0).strip()
        return None

    found = {k: find(cfg) for k, cfg in wanted.items()
             if cfg.get("sheets") is None or sheet_name in cfg["sheets"]}
    return {k: v for k, v in found.items() if v is not None}


def get_workbook(file_path):
    wb = load_workbook(file_path, data_only=True)
    return wb