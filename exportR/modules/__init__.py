# import sys
# import os

# sys.path.insert(0, os.path.dirname(__file__))

from .excel import get_workbook, find_values
from .folder import find_excel_files, get_codes
from .excel_write import write_daily_report
from .hs_code import (
    load_hs_codes,
    load_active_hs_codes,
    list_active_hs_codes,
    normalize_code,
    describe_hs_codes,
    get_sheet_url,
    set_sheet_url,
    sync_hs_codes_from_sheet,
    reset_hs_codes,
)
from .ctu import (
    run_ctu_batch,
    DEFAULT_FILE_KEY,
    DEFAULT_PRINT_CONFIGS,
    DEFAULT_SHEET_CONFIGS,
    FULL,
    normalize_configs,
    parse_saved_configs,
)
from .settings import get_secret, get_setting, set_secret, set_setting
from .errors import describe_error
from .attach import (
    attach_files_to_pdf,
    AttachError,
    probe_page_count,
    kind_of,
    DEFAULT_STYLE,
    FILE_TYPES,
    SUPPORTED_EXTS,
)