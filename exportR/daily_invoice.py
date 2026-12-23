import os
import re
import logging
from collections import Counter
from datetime import datetime
from modules import (
    get_workbook,
    find_values,
    find_excel_files,
    get_codes,
    describe_error,
)

logger = logging.getLogger("exportR." + __name__)

switch = {
    '1': "AIR",
    '2': "SEA",
    '3': "SEA",
    '4': "TRUCK"
}

patterns = {
    "declareCode": {
        "kw": "Số tờ khai",
        "regex": None,
        "files": [r"ToKhai.*_\d+"],
        "sheets": None
    },
    "typeCode": {
        "kw": "Mã loại hình",
        # "regex": r"[A-Z0-9]+",
        "regex": None,
        "files": [r"ToKhai.*_\d+"],
        "sheets": None
    },
    "internalCode": {
        "kw": "Số quản lý của nội bộ doanh nghiệp",
        # "regex": r"[A-Z0-9]+",
        "regex": None,
        "files": [r"ToKhai.*_\d+"],
        "sheets": None,
        "merged": True
    },
    "routeType": {
        "kw": "Mã phân loại kiểm tra",
        "regex": r"\d",
        "files": [r"ToKhai.*_\d+"],
        "sheets": None
    },
    "term": {
        "kw": "Tổng trị giá hóa đơn",
        "regex": None,
        "files": [r"ToKhai.*_\d+"],
        "sheets": None
    },
    "date": {
        "kw": "Ngày đăng ký",
        "regex": None,
        "files": [r"ToKhai.*"],
        "sheets": None
    },
    "invoice": {
        "kw": "NO.",
        "regex": None,
        "files": [r"合同_发票_箱单.*"],
        "sheets": ['INVForm']
    },
    "method": {
        "kw": "Ship By:",
        "regex": r"(?i)(air|truck|sea)",
        "files": [r"合同_发票_箱单.*"],
        "sheets": None
    },
}

def get_data(daily_invoice_folder, problems):
    # folder = r"C:\Users\datnt4\Documents\06.04\1. NVL - 9365 - E20260403058  - LENOVOVN20260406003 - 6.4.2026 - GC - 2PK - E11- TRUCK"
    folder = str(daily_invoice_folder)

    fromCode = get_form_code(daily_invoice_folder.name)
    # print(nvlCode, bill, invoice)
    # return

    files = find_excel_files(folder)

    declare_codes = []
    type_codes = []
    internal_codes = []
    route_types = []
    terms = []
    dates = []
    tmses = []
    invoices = []
    methods = []
    isDone = False
    for f in files:
        
        try:
            values = find_values(f, patterns)
        except Exception as e:
            logger.exception(f"Failed to read values from file: {f}")
            problems.append(f"{os.path.basename(f)} ({describe_error(e, f)})")
            continue
            
        if values["declareCode"]:
            declare_codes.append(values["declareCode"].strip())
        if values["typeCode"]:
            type_codes.append(values["typeCode"].strip())
        if values["internalCode"]:
            logger.info(f"[{folder}] Found 'Số quản lý của nội bộ doanh nghiệp' = {values['internalCode'].strip()!r} in file: {f}")
            internal_codes.append(values["internalCode"].strip())
        if values["routeType"]:
            route_types.append(values["routeType"].strip())
        # if values["term"]:
        #     terms.append(values["term"].strip())
        if values["date"]:
            dates.append(values["date"].strip())
        if values["invoice"]:
            invoices.append(values["invoice"].strip())
        if values["method"]:
            methods.append(values["method"].strip().upper())
        if "QDTQ" in f:
            isDone = True

        if "合同_发票_箱单" in f:
            tms = get_tms_code(f)
            if tms:
                tmses.append(tms)   

    declareCode = pick_value(filter_invoices(declare_codes), folder, r"[A-Za-z0-9]+")
    typeCode = pick_value(type_codes, folder, r"[A-Za-z0-9]+")
    internalCode = pick_value(internal_codes, folder, r"\b3\d*\b") if typeCode == "E15" else None
    if internalCode:
        internalCode = internalCode + "0"
    routeType = pick_value(route_types, folder, r"[A-Za-z0-9]+")
    term = pick_value(terms, folder, r'^\s*[^-]+\s*-\s*([^-]+)\s*-', 1)
    date = pick_value(dates, folder, r'\b(0[1-9]|[12][0-9]|3[01])/(0[1-9]|1[0-2])/\d{4} ([01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]\b')
    tms = pick_value(tmses)
    invoice = pick_value(invoices, folder)
    method = pick_value(type_codes, folder, r'(\d+)\s*(?=\[)', 1)
    method_str = pick_value(methods, folder)

    nvlCode, bill = get_codes(daily_invoice_folder.name, invoice)
    month = None
    if date:
        try:
            month = datetime.strptime(date, "%d/%m/%Y %H:%M:%S").month
        except (ValueError, TypeError):
            logger.warning(f"Could not parse date {date!r} in folder: {folder}")

    logger.debug(f"[{folder}] type-code method={method!r}, ship-by method={method_str!r}")
    if method:
        method = switch.get(method.strip(), method_str)
    else:
        method = method_str

    if method == "TRUCK" and typeCode:
        method = method + "-" + typeCode

    logger.debug(f"[{folder}] resolved method={method!r}, declareCode={declareCode!r} (candidates={declare_codes})")
    return {
        "nvlCode": nvlCode.replace(" ", ""),
        "bill": bill,
        "invoice": invoice,
        "declareCode": declareCode,
        "typeCode": typeCode,
        "internalCode": internalCode,
        "routeType": routeType,
        "term": term,
        "date": date,
        "month": month,
        "tms": tms,
        "formCode": fromCode,
        "method": method,
        "isDone": isDone
    }

def filter_invoices(invoices):
    has_10 = any(inv.startswith("10") for inv in invoices)
    has_30 = any(inv.startswith("30") for inv in invoices)

    if len(invoices) >= 2 and has_10 and has_30:
        filtered = [inv for inv in invoices if not inv.startswith("30")]
        logger.debug(f"Invoice candidates {invoices} -> filtered out 30-prefixed dupes: {filtered}")
        return filtered

    return invoices

def get_form_code(folder_name): 
    parts = [p.strip() for p in folder_name.split("-")]

    for p in parts:
        if p == "GC" or p == "CX":
            return p
    return "GC"

def get_tms_code(file_name):
    m = re.search(r'(?<=合同_发票_箱单_)I\d+', file_name)

    if m:
        return m.group(0).strip()
    return None

def pick_value(values, folder=None, format_regex=None, group_index=0):
    if not values:
        return None

    # NEW: transform values using regex group(0)
    if format_regex:
        pattern = re.compile(format_regex)
        new_values = []

        for v in values:
            m = pattern.search(str(v))
            if m:
                new_values.append(m.group(group_index))

        values = new_values

    if not values:
        return None

    # keep only normal values
    # values = [v for v in values if is_normal(v)]

    counter = Counter(values)
    most_common = counter.most_common()

    # if top count > 1 → return most frequent
    if most_common[0][1] > 1:
        return most_common[0][0]

    # Find all values that appear in 
    if folder:
        matched = [v for v in values if v in folder]
        if matched:
            return ";".join(matched)

    # fallback → join all
    return ";".join(values)

# Filter out special characters (keep letters, numbers, maybe _)
def is_normal(v):
    return re.fullmatch(r"[A-Za-z0-9]+", v) is not None    