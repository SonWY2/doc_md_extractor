"""
COM automation helpers for headless Office application access via pywin32.

Office Click-to-Run (C2R) 설치 환경에서는 win32com.client.Dispatch()가
"서버 실행이 실패했습니다" 오류를 일으킬 수 있습니다.

전략:
1. gencache.EnsureDispatch() 시도 (EarlyBind, 가장 빠름)
2. 실패 시 subprocess로 Office 앱 직접 실행 후 GetActiveObject()로 연결
3. 열린 문서가 끝나면 Quit() 호출

gencache를 쓸 때 처음에는 타입 라이브러리를 생성하므로 느릴 수 있습니다.
이후 실행은 캐시에서 바로 로드됩니다.
"""
import logging
import subprocess
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Generator, Optional

logger = logging.getLogger(__name__)

try:
    import pythoncom
    import pywintypes
    import win32com.client
    import win32com.client.gencache
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False
    logger.warning("pywin32 is not installed. COM-based extraction will not be available.")


def _check_win32():
    if not WIN32_AVAILABLE:
        raise ImportError(
            "pywin32 is required for COM-based document extraction. "
            "Install it with: pip install pywin32"
        )


# ─────────────────────────────────────────────────────────────
# Office 실행 파일 탐색
# ─────────────────────────────────────────────────────────────

_OFFICE_SEARCH_ROOTS = [
    r"C:\Program Files\Microsoft Office\Root\Office16",
    r"C:\Program Files\Microsoft Office\Office16",
    r"C:\Program Files (x86)\Microsoft Office\Root\Office16",
    r"C:\Program Files (x86)\Microsoft Office\Office16",
    r"C:\Program Files\Microsoft Office\Office15",
    r"C:\Program Files (x86)\Microsoft Office\Office15",
]

_EXE_NAMES = {
    "Word": "WINWORD.EXE",
    "Excel": "EXCEL.EXE",
    "PowerPoint": "POWERPNT.EXE",
}


def _find_office_exe(app_name: str) -> Optional[str]:
    """Find the Office application executable path by searching common install dirs."""
    exe_name = _EXE_NAMES.get(app_name)
    if not exe_name:
        return None
    for root in _OFFICE_SEARCH_ROOTS:
        candidate = Path(root) / exe_name
        if candidate.exists():
            return str(candidate)
    return None


def _dispatch_app(prog_id: str):
    """
    Try to get a COM dispatch object using multiple strategies.
    
    1. gencache.EnsureDispatch (EarlyBind) — best attribute resolution
    2. win32com.client.Dispatch (standard, works if COM server is accessible)
    3. GetActiveObject (connect to already-running instance)
    """
    # Strategy 1: EarlyBind via gencache
    try:
        app = win32com.client.gencache.EnsureDispatch(prog_id)
        logger.debug("EnsureDispatch OK: %s", prog_id)
        return app, False  # (app, is_new_instance)
    except Exception as e:
        logger.debug("EnsureDispatch failed for %s: %s", prog_id, e)

    # Strategy 2: Standard Dispatch
    try:
        app = win32com.client.Dispatch(prog_id)
        logger.debug("Dispatch OK: %s", prog_id)
        return app, False
    except Exception as e:
        logger.debug("Dispatch failed for %s: %s", prog_id, e)

    # Strategy 3: GetActiveObject (connecting to already running instance)
    try:
        app = win32com.client.GetActiveObject(prog_id)
        logger.debug("GetActiveObject OK: %s", prog_id)
        return app, False
    except Exception as e:
        logger.debug("GetActiveObject failed for %s: %s", prog_id, e)

    raise RuntimeError(f"All dispatch strategies failed for '{prog_id}'")


def _launch_and_connect(app_name: str, prog_id: str, wait_secs: float = 4.0):
    """
    Launch Office app via subprocess, then connect via GetActiveObject.
    Returns (app, proc).
    """
    exe_path = _find_office_exe(app_name)
    if not exe_path:
        raise FileNotFoundError(
            f"Could not find {app_name} executable in: {_OFFICE_SEARCH_ROOTS}"
        )

    logger.info("Launching %s: %s", app_name, exe_path)
    proc = subprocess.Popen(
        [exe_path, "/Automation"],
        creationflags=subprocess.CREATE_NO_WINDOW,
    )

    # Wait and retry connecting
    deadline = time.time() + wait_secs
    last_exc = None
    while time.time() < deadline:
        time.sleep(0.5)
        try:
            # Try EarlyBind first after launch
            try:
                app = win32com.client.gencache.EnsureDispatch(prog_id)
                logger.debug("EnsureDispatch connected after launch: %s", prog_id)
                return app, proc
            except Exception:
                pass
            app = win32com.client.GetActiveObject(prog_id)
            logger.debug("GetActiveObject connected after launch: %s", prog_id)
            return app, proc
        except Exception as e:
            last_exc = e

    proc.terminate()
    raise RuntimeError(
        f"Could not connect to {prog_id} after launching {exe_path}: {last_exc}"
    )


# ─────────────────────────────────────────────────────────────
# Context managers
# ─────────────────────────────────────────────────────────────

@contextmanager
def word_app_context() -> Generator:
    """
    Context manager for a headless Word.Application instance.

    Tries EnsureDispatch → Dispatch → GetActiveObject → subprocess launch.
    On exit, quits the application only if we created a new instance.
    """
    _check_win32()
    pythoncom.CoInitialize()
    app = None
    proc = None
    is_new = True

    try:
        try:
            app, is_new = _dispatch_app("Word.Application")
        except RuntimeError as e:
            logger.info("All dispatch strategies failed, launching via subprocess: %s", e)
            app, proc = _launch_and_connect("Word", "Word.Application")
            is_new = True

        # Headless settings
        try:
            app.Visible = False
        except Exception:
            pass
        try:
            app.DisplayAlerts = 0  # wdAlertsNone = 0
        except Exception:
            pass

        yield app

    finally:
        if app is not None and is_new:
            try:
                app.Quit(False)
                logger.debug("Quit Word.Application")
            except Exception as e:
                logger.debug("Could not quit Word: %s", e)
        if proc is not None:
            try:
                proc.wait(timeout=5)
            except Exception:
                try:
                    proc.terminate()
                except Exception:
                    pass
        pythoncom.CoUninitialize()


@contextmanager
def excel_app_context() -> Generator:
    """Context manager for a headless Excel.Application instance."""
    _check_win32()
    pythoncom.CoInitialize()
    app = None
    proc = None
    is_new = True

    try:
        try:
            app, is_new = _dispatch_app("Excel.Application")
        except RuntimeError as e:
            logger.info("Launching Excel via subprocess: %s", e)
            app, proc = _launch_and_connect("Excel", "Excel.Application")
            is_new = True

        try:
            app.Visible = False
        except Exception:
            pass
        try:
            app.DisplayAlerts = False
        except Exception:
            pass
        try:
            app.ScreenUpdating = False
        except Exception:
            pass
        try:
            app.EnableEvents = False
        except Exception:
            pass
        try:
            app.AskToUpdateLinks = False
        except Exception:
            pass

        yield app

    finally:
        if app is not None and is_new:
            try:
                app.Quit()
                logger.debug("Quit Excel.Application")
            except Exception as e:
                logger.debug("Could not quit Excel: %s", e)
        if proc is not None:
            try:
                proc.wait(timeout=5)
            except Exception:
                try:
                    proc.terminate()
                except Exception:
                    pass
        pythoncom.CoUninitialize()


@contextmanager
def ppt_app_context() -> Generator:
    """Context manager for a headless PowerPoint.Application instance."""
    _check_win32()
    pythoncom.CoInitialize()
    app = None
    proc = None
    is_new = True

    try:
        try:
            app, is_new = _dispatch_app("PowerPoint.Application")
        except RuntimeError as e:
            logger.info("Launching PowerPoint via subprocess: %s", e)
            app, proc = _launch_and_connect("PowerPoint", "PowerPoint.Application")
            is_new = True

        # PowerPoint: Visible setting is tricky; rely on WithWindow=False per presentation
        try:
            app.Visible = 0  # msoFalse
        except Exception:
            pass

        yield app

    finally:
        if app is not None and is_new:
            try:
                app.Quit()
                logger.debug("Quit PowerPoint.Application")
            except Exception as e:
                logger.debug("Could not quit PowerPoint: %s", e)
        if proc is not None:
            try:
                proc.wait(timeout=5)
            except Exception:
                try:
                    proc.terminate()
                except Exception:
                    pass
        pythoncom.CoUninitialize()


def quit_com_app(app, save_changes: bool = False):
    """Safely quit a COM application."""
    try:
        app.Quit(save_changes)
    except Exception:
        try:
            app.Quit()
        except Exception as e:
            logger.debug("Error quitting COM app: %s", e)
