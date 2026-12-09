import logging
import os
import time
from typing import Optional

import win32api
import win32con
import win32gui
import win32process
import pywintypes
import wmi

logger = logging.getLogger(__name__)


def get_app_path(hwnd) -> Optional[str]:
    """Get application path given hwnd."""
    path = None

    _, pid = win32process.GetWindowThreadProcessId(hwnd)
    process = win32api.OpenProcess(
        0x0400, False, pid
    )  # PROCESS_QUERY_INFORMATION = 0x0400

    try:
        path = win32process.GetModuleFileNameEx(process, 0)
    finally:
        win32api.CloseHandle(process)

    return path


def get_app_name(hwnd) -> Optional[str]:
    """Get application filename given hwnd."""
    path = get_app_path(hwnd)

    if path is None:
        return None

    return os.path.basename(path)


def get_window_title(hwnd):
    return win32gui.GetWindowText(hwnd)


def get_active_window_handle():
    hwnd = win32gui.GetForegroundWindow()
    return hwnd


def _rect_to_list(rect):
    return list(rect)


def get_window_metadata(hwnd) -> dict:
    """Return generic, non-content metadata for a Windows window."""
    thread_id, pid = win32process.GetWindowThreadProcessId(hwnd)
    metadata = {
        "window_handle": int(hwnd),
        "process_id": int(pid),
        "thread_id": int(thread_id),
        "window_class": win32gui.GetClassName(hwnd),
        "visible": bool(win32gui.IsWindowVisible(hwnd)),
        "minimized": bool(win32gui.IsIconic(hwnd)),
        "maximized": bool(win32gui.IsZoomed(hwnd)),
    }

    try:
        metadata["window_rect"] = _rect_to_list(win32gui.GetWindowRect(hwnd))
    except (AttributeError, OSError, pywintypes.error):
        logger.debug("Unable to read window rectangle", exc_info=True)

    try:
        monitor = win32api.MonitorFromWindow(
            hwnd, win32con.MONITOR_DEFAULTTONEAREST
        )
        monitor_info = win32api.GetMonitorInfo(monitor)
        metadata["monitor"] = {
            "device": monitor_info.get("Device"),
            "monitor_rect": _rect_to_list(monitor_info["Monitor"]),
            "work_area": _rect_to_list(monitor_info["Work"]),
        }
    except (AttributeError, OSError, KeyError, pywintypes.error):
        logger.debug("Unable to read monitor metadata", exc_info=True)

    return metadata


def _uia_property(element_info, name, default=None):
    try:
        return getattr(element_info, name)
    except Exception:
        return default


def _uia_rectangle(rectangle):
    if rectangle is None:
        return None
    try:
        return {
            "left": rectangle.left,
            "top": rectangle.top,
            "right": rectangle.right,
            "bottom": rectangle.bottom,
        }
    except (AttributeError, TypeError):
        return None


def get_ui_automation_snapshot(
    hwnd, app_name=None, config=None, max_depth=6, max_elements=250
) -> dict:
    """Return a bounded UI Automation tree for a window.

    Values are read only when explicitly enabled for both the application and
    the control name. Password controls are always excluded.
    """
    from pywinauto import Desktop

    config = config or {}
    if not config.get("enabled", True):
        return {"elements": [], "truncated": False, "values_read": 0}

    max_depth = int(config.get("max_depth", max_depth))
    max_elements = int(config.get("max_elements", max_elements))
    max_value_length = int(config.get("max_value_length", 500))
    allowed_apps = {
        str(value).lower() for value in config.get("allowed_apps", [])
    }
    allowed_control_names = {
        str(value).casefold() for value in config.get("allowed_control_names", [])
    }
    read_values = bool(config.get("read_allowed_values", False)) and (
        not allowed_apps or (app_name or "").lower() in allowed_apps
    )

    root = Desktop(backend="uia").window(handle=hwnd)
    snapshot = {"elements": [], "truncated": False, "values_read": 0}

    def visit(wrapper, depth):
        if len(snapshot["elements"]) >= max_elements:
            snapshot["truncated"] = True
            return

        info = wrapper.element_info
        control_type = _uia_property(info, "control_type")
        name = _uia_property(info, "name")
        element = {
            "depth": depth,
            "control_type": control_type,
            "name": name,
            "automation_id": _uia_property(info, "automation_id"),
            "framework_id": _uia_property(info, "framework_id"),
            "process_id": _uia_property(info, "process_id"),
            "native_window_handle": _uia_property(info, "handle"),
            "enabled": _uia_property(info, "enabled"),
            "visible": _uia_property(info, "visible"),
            "rectangle": _uia_rectangle(_uia_property(info, "rectangle")),
        }

        is_password = bool(_uia_property(info, "is_password", False))
        control_name = str(name or "").casefold()
        if (
            read_values
            and control_type == "Edit"
            and not is_password
            and control_name in allowed_control_names
        ):
            try:
                value = wrapper.get_value()
            except Exception:
                value = None
            if isinstance(value, str):
                element["value"] = value[:max_value_length]
                snapshot["values_read"] += 1

        snapshot["elements"].append(element)

        if depth >= max_depth:
            return

        try:
            children = wrapper.children()
        except Exception:
            logger.debug("Unable to enumerate UI Automation children", exc_info=True)
            return

        for child in children:
            visit(child, depth + 1)
            if snapshot["truncated"]:
                return

    visit(root, 0)
    return snapshot


def get_spotify_context(hwnd, max_elements=250) -> dict:
    """Read Spotify UI Automation text exposed by the active Spotify window.

    Spotify's UI structure changes over time, so this returns bounded raw
    control metadata instead of assuming fixed automation IDs. It does not
    use keyboard hooks, clipboard data, or Windows Media Session.
    """
    from pywinauto import Desktop

    root = Desktop(backend="uia").window(handle=hwnd)
    context = {
        "visible_text": [],
        "editable_fields": [],
        "truncated": False,
    }

    try:
        controls = [root] + root.descendants()
    except Exception:
        logger.debug("Unable to enumerate Spotify UI Automation controls", exc_info=True)
        return context

    for control in controls[:max_elements]:
        try:
            info = control.element_info
            control_type = _uia_property(info, "control_type")
            name = _uia_property(info, "name")
            if not isinstance(name, str) or not name.strip():
                continue

            item = {
                "control_type": control_type,
                "name": name[:500],
                "automation_id": _uia_property(info, "automation_id"),
            }

            if control_type == "Edit":
                try:
                    value = control.get_value()
                except Exception:
                    value = None
                if isinstance(value, str) and value.strip():
                    item["value"] = value[:500]
                context["editable_fields"].append(item)
            elif control_type in {"Text", "Button", "ListItem", "TabItem"}:
                context["visible_text"].append(item)
        except Exception:
            logger.debug("Unable to read Spotify UI Automation control", exc_info=True)

    if len(controls) > max_elements:
        context["truncated"] = True

    return context


def get_excel_context() -> dict:
    """Return non-content metadata for the active Excel workbook and worksheet.

    GetActiveObject is intentionally used instead of Dispatch so that the
    watcher never starts Excel as a side effect of collecting metadata.
    """
    try:
        import win32com.client

        excel = win32com.client.GetActiveObject("Excel.Application")
        workbook = excel.ActiveWorkbook
        worksheet = excel.ActiveSheet
        cell = excel.ActiveCell
        context = {}

        if workbook is not None and workbook.Name:
            context["workbook"] = workbook.Name
        if worksheet is not None and worksheet.Name:
            context["worksheet"] = worksheet.Name
        if cell is not None and cell.Address:
            context["cell"] = cell.Address

        return context
    except (AttributeError, OSError):
        return {}
    except pywintypes.com_error:
        logger.debug("Unable to read active Excel metadata", exc_info=True)
        return {}


# WMI-version, used as fallback if win32gui/win32process/win32api fails (such as for "run as admin" processes)

c = wmi.WMI()

"""
Much of this derived from: http://stackoverflow.com/a/14973422/965332
"""


def get_app_name_wmi(hwnd) -> Optional[str]:
    """Get application filename given hwnd."""
    name = None
    _, pid = win32process.GetWindowThreadProcessId(hwnd)
    for p in c.query("SELECT Name FROM Win32_Process WHERE ProcessId = %s" % str(pid)):
        name = p.Name
        break
    return name


def get_app_path_wmi(hwnd) -> Optional[str]:
    """Get application path given hwnd."""
    path = None

    _, pid = win32process.GetWindowThreadProcessId(hwnd)
    for p in c.query(
        "SELECT ExecutablePath FROM Win32_Process WHERE ProcessId = %s" % str(pid)
    ):
        path = p.ExecutablePath
        break

    return path


if __name__ == "__main__":
    while True:
        hwnd = get_active_window_handle()
        print("Title:", get_window_title(hwnd))
        print("App:        ", get_app_name(hwnd))
        print("App (wmi):  ", get_app_name_wmi(hwnd))
        print("Path:       ", get_app_path(hwnd))
        print("Path (wmi): ", get_app_path_wmi(hwnd))

        time.sleep(1.0)
