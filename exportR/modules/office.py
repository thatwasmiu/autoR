import logging
from contextlib import contextmanager

import pythoncom
import win32com.client

logger = logging.getLogger("exportR." + __name__)


@contextmanager
def office_app(prog_id):
    """A private, hidden Excel/Word that always quits. Safe to call from any thread."""
    # Each thread must start COM itself. No CoUninitialize: callers may still hold
    # COM references here, and Windows cleans up when the short-lived thread ends.
    pythoncom.CoInitialize()
    # DispatchEx: always our own instance, never the one the user is working in
    app = win32com.client.DispatchEx(prog_id)
    try:
        app.Visible = False
        app.DisplayAlerts = False
        app.AutomationSecurity = 3  # never run macros from emailed files
        yield app
    finally:
        try:
            app.Quit()
        except Exception:
            logger.exception(f"Failed to quit {prog_id}")
