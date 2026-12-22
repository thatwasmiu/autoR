import time


def retry_locked(action, *args, attempts=4, delay=1):
    """Run a file action, waiting out short locks such as OneDrive syncing."""
    for attempt in range(1, attempts + 1):
        try:
            return action(*args)
        except PermissionError as e:
            if attempt == attempts:
                raise PermissionError(
                    f"File đang mở hoặc OneDrive đang khoá, hãy đóng file rồi chạy lại: {e.filename}"
                ) from e
            time.sleep(delay)
