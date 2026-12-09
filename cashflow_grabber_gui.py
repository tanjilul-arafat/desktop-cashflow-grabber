import calendar
import copy
import ctypes
import ctypes.wintypes
import glob
import json
import os
import queue
import re
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

_UNSET = object()
_DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = -4
_PROCESS_PER_MONITOR_DPI_AWARE = 2
_PROCESS_SYSTEM_DPI_AWARE = 1
_E_ACCESSDENIED_VALUES = (0x80070005, -2147024891)
_DPI_AWARENESS_MODE = "unset"


def enable_dpi_awareness(
    force: bool = False,
    _os_name: str | None = None,
    _user32=_UNSET,
    _shcore=_UNSET,
) -> str:
    """Initialize Windows DPI awareness before UI/coordinate capture calls."""
    global _DPI_AWARENESS_MODE
    has_overrides = (_os_name is not None) or (_user32 is not _UNSET) or (_shcore is not _UNSET)
    if not force and _DPI_AWARENESS_MODE != "unset" and not has_overrides:
        return _DPI_AWARENESS_MODE

    def _save_mode(mode: str) -> str:
        global _DPI_AWARENESS_MODE
        if not has_overrides:
            _DPI_AWARENESS_MODE = mode
        return mode

    plat = os.name if _os_name is None else _os_name
    if plat != "nt":
        return _save_mode("unsupported")

    u32 = getattr(getattr(ctypes, "windll", None), "user32", None) if _user32 is _UNSET else _user32

    if u32 is not None and hasattr(u32, "SetProcessDpiAwarenessContext"):
        try:
            fn = u32.SetProcessDpiAwarenessContext
            if hasattr(fn, "argtypes") and hasattr(fn, "restype"):
                fn.argtypes = [ctypes.c_void_p]
                fn.restype = ctypes.c_bool
            if bool(fn(ctypes.c_void_p(_DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2))):
                return _save_mode("per_monitor_v2")
        except (AttributeError, OSError, ValueError, TypeError):
            pass

    if _shcore is not _UNSET:
        sh = _shcore
    else:
        try:
            sh = getattr(getattr(ctypes, "windll", None), "shcore", None)
        except (AttributeError, OSError):
            sh = None

    if sh is not None and hasattr(sh, "SetProcessDpiAwareness"):
        try:
            hr = sh.SetProcessDpiAwareness(_PROCESS_PER_MONITOR_DPI_AWARE)
            if hr == 0:
                return _save_mode("per_monitor")
            if hr in _E_ACCESSDENIED_VALUES:
                return _save_mode("already_set")
            hr_sys = sh.SetProcessDpiAwareness(_PROCESS_SYSTEM_DPI_AWARE)
            if hr_sys == 0:
                return _save_mode("system")
            if hr_sys in _E_ACCESSDENIED_VALUES:
                return _save_mode("already_set")
        except (AttributeError, OSError, ValueError, TypeError):
            pass

    if u32 is not None and hasattr(u32, "SetProcessDPIAware"):
        try:
            if bool(u32.SetProcessDPIAware()):
                return _save_mode("system")
        except (AttributeError, OSError, ValueError, TypeError):
            pass

    return _save_mode("unsupported")


def get_display_dpi_info(_os_name: str | None = None, _user32=_UNSET) -> dict:
    """Return process DPI awareness mode and current primary system DPI / scale percentage."""
    dpi = 96
    plat = os.name if _os_name is None else _os_name
    if plat == "nt":
        u32 = (globals().get("user32") or getattr(getattr(ctypes, "windll", None), "user32", None)) if _user32 is _UNSET else _user32
        if u32 is not None and hasattr(u32, "GetDpiForSystem"):
            try:
                val = int(u32.GetDpiForSystem())
                if val >= 48:
                    dpi = val
            except (AttributeError, OSError, ValueError, TypeError):
                pass
    return {
        "dpi_awareness": _DPI_AWARENESS_MODE,
        "dpi": dpi,
        "scale_pct": int(round((dpi * 100.0) / 96.0)),
    }


DPI_AWARENESS_MODE = enable_dpi_awareness()

import numpy as np
import pyautogui
import pyperclip
from PIL import Image, ImageGrab

try:
    import cv2
except ImportError:
    cv2 = None

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.15

user32 = ctypes.windll.user32
kernel32 = ctypes.windll.kernel32

WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
WM_COMMAND = 0x0111
CB_GETCOUNT = 0x0146
CB_GETCURSEL = 0x0147
CB_GETLBTEXT = 0x0148
CB_GETLBTEXTLEN = 0x0149
CB_SETCURSEL = 0x014E
CB_SHOWDROPDOWN = 0x014F
CBN_SELCHANGE = 1
_FORM_WINDOW_CLASSES = {"thunderrt6formdc", "thunderrt6mdiform", "#32770", "mdiclient"}


class _GUITHREADINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", ctypes.wintypes.DWORD),
        ("flags", ctypes.wintypes.DWORD),
        ("hwndActive", ctypes.wintypes.HWND),
        ("hwndFocus", ctypes.wintypes.HWND),
        ("hwndCapture", ctypes.wintypes.HWND),
        ("hwndMenuOwner", ctypes.wintypes.HWND),
        ("hwndMoveSize", ctypes.wintypes.HWND),
        ("hwndCaret", ctypes.wintypes.HWND),
        ("rcCaret", ctypes.wintypes.RECT),
    ]


for _fn_name, _args, _res in (
    ("SendMessageW", [ctypes.c_void_p, ctypes.wintypes.UINT, ctypes.c_size_t, ctypes.c_ssize_t], ctypes.c_ssize_t),
    ("WindowFromPoint", [ctypes.wintypes.POINT], ctypes.wintypes.HWND),
):
    if hasattr(user32, _fn_name):
        _fn = getattr(user32, _fn_name)
        _fn.argtypes = _args
        _fn.restype = _res

GUI_TITLE_PREFIX = "Cash Flow Grabber"
VALID_ACTIONS = {
    "click",
    "type_text",
    "key",
    "hotkey",
    "set_save_folder",
    "save_export_file",
    "select_dropdown_option",
    "set_date_picker",
}
NON_ERP_WINDOW_KEYWORDS = (
    "windows powershell",
    "command prompt",
    "cmd.exe",
    "py.exe",
    "program manager",
    "windows default lock screen",
    "cash flow grabber",
    " - excel",
    ".xlsx",
)
DEFAULT_APP_PATH = r"C:\Program Files\ExampleERP\ERPDesktopApp.exe"
DEFAULT_USERNAME = ""
DEFAULT_EXPORT_FILENAME = "Cash Flow - Sub-Business Wise_CompF.xls"
DEFAULT_PERIOD_YEAR = 2026
DEFAULT_PERIOD_MONTH = 10
SOP_EXPECTED_EXPORTS = [
    "Cash Flow by Business_CompA.xls",
    "Cash Flow - Sub-Business Wise_CompA.xls",
    "Group Cash Flow Statement_Group.xls",
    "Cash Flow by Business_CompB.xls",
    "Cash Flow - Sub-Business Wise_CompC.xls",
    "Cash Flow - Sub-Business Wise_CompD.xls",
    "Cash Flow by Business_CompE.xls",
    "Cash Flow - Sub-Business Wise_CompE.xls",
    "Cash Flow - Sub-Business Wise_CompF.xls",
]
REPORT_TYPE_ALIASES = {
    "by_business": "by_business",
    "cash flow by business": "by_business",
    "accounts > cash flow > cash flow by business": "by_business",
    "sub_business_wise": "sub_business_wise",
    "cash flow - sub-business wise": "sub_business_wise",
    "cash flow - sub business wise": "sub_business_wise",
    "accounts > cash flow > cash flow - sub-business wise": "sub_business_wise",
    "accounts > cash flow > cash flow - sub business wise": "sub_business_wise",
    "group_cash_flow": "group_cash_flow",
    "group cash flow statement": "group_cash_flow",
    "group report > group cash flow statement": "group_cash_flow",
}


def resolve_report_template_key(report_type: str, templates: dict | None = None) -> str:
    """Resolve a template key or menu-path label (e.g. 'Accounts > Cash Flow > ...') to a template name."""
    raw = str(report_type or "").strip()
    if not raw:
        return "sub_business_wise"
    if isinstance(templates, dict) and raw in templates:
        return raw
    norm = re.sub(r"\s*>\s*", " > ", re.sub(r"\s+", " ", raw)).lower()
    return REPORT_TYPE_ALIASES.get(norm, raw)


def resolve_base_dir() -> str:
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        if (
            os.path.isfile(os.path.join(exe_dir, "grabber_config.json"))
            or os.path.isfile(os.path.join(exe_dir, "config.example.json"))
        ):
            return exe_dir
        if os.path.basename(exe_dir).lower() == "dist":
            parent = os.path.dirname(exe_dir)
            if (
                os.path.isfile(os.path.join(parent, "grabber_config.json"))
                or os.path.isfile(os.path.join(parent, "config.example.json"))
                or os.path.isdir(os.path.join(parent, "assets"))
            ):
                return parent
        return exe_dir
    return os.path.dirname(os.path.abspath(__file__))


def resolve_config_path(config_path: str | None = None, base_dir: str | None = None) -> str:
    base = os.path.abspath(base_dir or resolve_base_dir())
    raw = str(config_path or "").strip().strip('"').strip("'").strip()
    if raw:
        expanded = os.path.expanduser(os.path.expandvars(raw))
        if os.path.isabs(expanded):
            return os.path.normpath(expanded)
        rel_to_base = os.path.normpath(os.path.join(base, expanded))
        if os.path.isfile(rel_to_base):
            return rel_to_base
        rel_to_cwd = os.path.normpath(os.path.abspath(expanded))
        if os.path.isfile(rel_to_cwd):
            return rel_to_cwd
        return rel_to_base

    candidates: list[str] = []
    for cfg_name in ("grabber_config.json", "config.example.json"):
        candidates.append(os.path.normpath(os.path.join(base, cfg_name)))
        if getattr(sys, "frozen", False):
            exe_dir = os.path.dirname(os.path.abspath(sys.executable))
            candidates.append(os.path.normpath(os.path.join(exe_dir, cfg_name)))
        candidates.append(os.path.normpath(os.path.join(os.getcwd(), cfg_name)))
        if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
            candidates.append(os.path.normpath(os.path.join(getattr(sys, "_MEIPASS"), cfg_name)))

    for cand in candidates:
        if os.path.isfile(cand):
            return cand
    return candidates[0]


BASE_DIR = resolve_base_dir()
DEFAULT_CONFIG = resolve_config_path(base_dir=BASE_DIR)
ASSETS_DIR = os.path.join(BASE_DIR, "assets")


def resolve_asset_path(target_image: str) -> str:
    raw = (target_image or "").strip()
    if not raw:
        return ""

    candidates: list[str] = []
    if os.path.isabs(raw):
        candidates.append(raw)
    else:
        candidates.append(os.path.join(BASE_DIR, raw))
        candidates.append(os.path.join(ASSETS_DIR, raw))
        candidates.append(os.path.join(ASSETS_DIR, os.path.basename(raw)))

    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass = getattr(sys, "_MEIPASS")
        candidates.append(os.path.join(meipass, raw))
        candidates.append(os.path.join(meipass, "assets", os.path.basename(raw)))

    for cand in candidates:
        norm = os.path.normpath(cand)
        if os.path.isfile(norm):
            return norm

    return os.path.normpath(candidates[0])


def get_window_title(hwnd: int) -> str:
    if not hwnd:
        return ""
    length = user32.GetWindowTextLengthW(hwnd)
    if length <= 0:
        return ""
    buf = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buf, length + 1)
    return buf.value


def _send_message(hwnd: int, msg: int, wparam: int = 0, lparam: int = 0) -> int:
    res = user32.SendMessageW(int(hwnd), int(msg), int(wparam), int(lparam))
    return int(res)


def _get_window_class_name(hwnd: int) -> str:
    if not hwnd:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(128)
        if user32.GetClassNameW(int(hwnd), buf, 128) > 0:
            return buf.value.strip().lower()
    except Exception:
        pass
    return ""


def find_dropdown_control_hwnds(
    parent_hwnd: int | None, click_xy: tuple[int, int] | None = None
) -> list[int]:
    candidates: list[int] = []
    seen: set[int] = set()

    def _add(cand: int | None, include_parent: bool = True):
        if not cand:
            return
        ci = int(cand)
        if parent_hwnd and ci == int(parent_hwnd):
            return
        if ci not in seen:
            try:
                if not user32.IsWindow(ci):
                    return
            except Exception:
                return
            cls = _get_window_class_name(ci)
            if cls not in _FORM_WINDOW_CLASSES:
                seen.add(ci)
                candidates.append(ci)
        if include_parent:
            try:
                p = user32.GetParent(ci)
                if p:
                    _add(int(p), include_parent=False)
            except Exception:
                pass

    if parent_hwnd:
        try:
            tid = user32.GetWindowThreadProcessId(int(parent_hwnd), None)
            if tid:
                gti = _GUITHREADINFO()
                gti.cbSize = ctypes.sizeof(_GUITHREADINFO)
                if user32.GetGUIThreadInfo(tid, ctypes.byref(gti)) and gti.hwndFocus:
                    _add(int(gti.hwndFocus))
        except Exception:
            pass

    if click_xy is not None:
        try:
            pt = ctypes.wintypes.POINT(int(click_xy[0]), int(click_xy[1]))
            pt_hwnd = user32.WindowFromPoint(pt)
            if pt_hwnd:
                _add(int(pt_hwnd))
        except Exception:
            pass

    try:
        gti = _GUITHREADINFO()
        gti.cbSize = ctypes.sizeof(_GUITHREADINFO)
        if user32.GetGUIThreadInfo(0, ctypes.byref(gti)) and gti.hwndFocus:
            _add(int(gti.hwndFocus))
    except Exception:
        pass

    return candidates


def read_control_text_win32(ctrl_hwnd: int) -> str:
    if not ctrl_hwnd:
        return ""
    cls = _get_window_class_name(ctrl_hwnd)
    if cls in _FORM_WINDOW_CLASSES:
        return ""

    try:
        cur_sel = _send_message(ctrl_hwnd, CB_GETCURSEL, 0, 0)
        if cur_sel >= 0:
            lb_len = _send_message(ctrl_hwnd, CB_GETLBTEXTLEN, cur_sel, 0)
            if 0 < lb_len <= 512:
                buf = ctypes.create_unicode_buffer(lb_len + 2)
                if _send_message(ctrl_hwnd, CB_GETLBTEXT, cur_sel, ctypes.addressof(buf)) >= 0:
                    txt = buf.value.strip()
                    if txt:
                        return txt
    except Exception:
        pass

    try:
        t_len = _send_message(ctrl_hwnd, WM_GETTEXTLENGTH, 0, 0)
        if 0 < t_len <= 512:
            buf = ctypes.create_unicode_buffer(t_len + 2)
            _send_message(ctrl_hwnd, WM_GETTEXT, t_len + 2, ctypes.addressof(buf))
            return buf.value.strip()
    except Exception:
        pass
    return ""


def read_dropdown_control_text(
    parent_hwnd: int | None, click_xy: tuple[int, int] | None = None
) -> str:
    for cand in find_dropdown_control_hwnds(parent_hwnd, click_xy):
        txt = read_control_text_win32(cand)
        if txt:
            return txt
    return ""


def try_win32_combobox_select(ctrl_hwnd: int, target_text: str) -> str | None:
    if not ctrl_hwnd:
        return None
    try:
        count = _send_message(ctrl_hwnd, CB_GETCOUNT, 0, 0)
    except Exception:
        return None
    if count <= 0:
        return None

    options: list[str] = []
    limit = min(int(count), 200)
    for idx in range(limit):
        try:
            lb_len = _send_message(ctrl_hwnd, CB_GETLBTEXTLEN, idx, 0)
            if lb_len <= 0 or lb_len > 512:
                options.append("")
                continue
            buf = ctypes.create_unicode_buffer(lb_len + 2)
            _send_message(ctrl_hwnd, CB_GETLBTEXT, idx, ctypes.addressof(buf))
            item_txt = buf.value.strip()
            options.append(item_txt)
            if dropdown_option_matches(item_txt, target_text):
                _send_message(ctrl_hwnd, CB_SETCURSEL, idx, 0)
                try:
                    parent = user32.GetParent(int(ctrl_hwnd))
                    ctrl_id = user32.GetDlgCtrlID(int(ctrl_hwnd))
                    if parent:
                        wparam = ((CBN_SELCHANGE & 0xFFFF) << 16) | (ctrl_id & 0xFFFF)
                        _send_message(int(parent), WM_COMMAND, wparam, int(ctrl_hwnd))
                    _send_message(ctrl_hwnd, CB_SHOWDROPDOWN, 0, 0)
                except Exception:
                    pass
                return item_txt
        except Exception:
            continue

    raise RuntimeError(
        f"Dropdown does not contain option matching '{target_text}'. Available options: {options[:12]}"
    )


def get_foreground_window_title() -> str:
    hwnd = user32.GetForegroundWindow()
    return get_window_title(hwnd)


def get_window_rect(hwnd: int) -> tuple[int, int, int, int] | None:
    if not hwnd or not user32.IsWindow(hwnd):
        return None
    rect = ctypes.wintypes.RECT()
    if not user32.GetWindowRect(hwnd, ctypes.byref(rect)):
        return None
    if rect.right <= rect.left or rect.bottom <= rect.top:
        return None
    return (int(rect.left), int(rect.top), int(rect.right), int(rect.bottom))


def list_visible_window_titles() -> list[str]:
    titles: list[str] = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def enum_cb(hwnd, _lparam):
        if user32.IsWindowVisible(hwnd):
            title = get_window_title(hwnd).strip()
            if title:
                titles.append(title)
        return True

    user32.EnumWindows(enum_cb, 0)
    return titles


def _should_skip_window(hwnd: int, title: str, ignore_hwnd: int | None = None) -> bool:
    if ignore_hwnd and hwnd == ignore_hwnd:
        return True
    if title.strip().lower().startswith(GUI_TITLE_PREFIX.lower()):
        return True
    return False


def is_window_responding(hwnd: int, title: str = "") -> bool:
    if "(not responding)" in (title or "").lower():
        return False
    if hwnd and hasattr(user32, "IsHungAppWindow"):
        try:
            if bool(user32.IsHungAppWindow(hwnd)):
                return False
        except Exception:
            pass
    return True


def maximize_window(hwnd: int) -> bool:
    if not hwnd or not user32.IsWindow(hwnd):
        return False
    user32.ShowWindow(hwnd, 3)  # SW_MAXIMIZE
    return True


def _normalize_window_title_for_match(text: str) -> str:
    t = re.sub(r"\s+", " ", (text or "").strip().lower())
    t = re.sub(r"\[\s+", "[", t)
    t = re.sub(r"\s+\]", "]", t)
    return t


def window_title_matches(title: str, expected_pattern: str) -> bool:
    raw_title = title or ""
    raw_pat = (expected_pattern or "").strip()
    if not raw_title or not raw_pat:
        return False

    if raw_pat.lower().startswith("regex:"):
        expr = raw_pat[6:].strip()
        return bool(expr and re.search(expr, raw_title, re.IGNORECASE))

    low_title = raw_title.lower()
    norm_title = _normalize_window_title_for_match(raw_title)
    for alt in raw_pat.split("|"):
        part = alt.strip()
        if not part:
            continue
        if part.lower() in low_title:
            return True
        norm_part = _normalize_window_title_for_match(part)
        if norm_part and norm_part in norm_title:
            return True
    return False


def find_matching_window(expected_win: str, ignore_hwnd: int | None = None) -> tuple[int, str] | None:
    exp = (expected_win or "").strip()
    if not exp:
        return None

    fg_hwnd = user32.GetForegroundWindow()
    if fg_hwnd and user32.IsWindowVisible(fg_hwnd):
        fg_title = get_window_title(fg_hwnd)
        if not _should_skip_window(int(fg_hwnd), fg_title, ignore_hwnd) and window_title_matches(fg_title, exp):
            return (int(fg_hwnd), fg_title)

    found: list[tuple[int, str]] = []
    erp_tops: list[tuple[int, str]] = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def enum_cb(hwnd, _lparam):
        if user32.IsWindowVisible(hwnd):
            title = get_window_title(hwnd)
            if title and not _should_skip_window(int(hwnd), title, ignore_hwnd):
                if window_title_matches(title, exp):
                    found.append((int(hwnd), title))
                    return False
                if "erp desktop app" in title.lower():
                    erp_tops.append((int(hwnd), title))
        return True

    user32.EnumWindows(enum_cb, 0)
    if found:
        return found[0]

    # Fallback: check direct visible MDI child windows of MDIClient (never dialog buttons)
    for top_hwnd, top_title in erp_tops:
        mdi_found: list[tuple[int, str]] = []

        @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        def child_cb(child_hwnd, _lparam):
            if user32.IsWindowVisible(child_hwnd):
                cls = _get_window_class_name(int(child_hwnd))
                if not cls.startswith("button"):
                    parent_cls = _get_window_class_name(user32.GetParent(int(child_hwnd)))
                    if parent_cls == "mdiclient":
                        ctitle = get_window_title(child_hwnd).strip()
                        if ctitle and (
                            window_title_matches(ctitle, exp) or window_title_matches(f"[{ctitle}]", exp)
                        ):
                            mdi_found.append((int(top_hwnd), f"{top_title} - [{ctitle}]"))
                            return False
            return True

        try:
            user32.EnumChildWindows(int(top_hwnd), child_cb, 0)
        except Exception:
            pass
        if mdi_found:
            return mdi_found[0]

    return None


def bring_window_to_front(hwnd: int) -> bool:
    if not hwnd or not user32.IsWindow(hwnd):
        return False

    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, 9)  # SW_RESTORE

    if user32.GetForegroundWindow() == hwnd:
        return True

    fg_hwnd = user32.GetForegroundWindow()
    cur_tid = kernel32.GetCurrentThreadId()
    fg_tid = user32.GetWindowThreadProcessId(fg_hwnd, None) if fg_hwnd else 0
    target_tid = user32.GetWindowThreadProcessId(hwnd, None)

    attached_fg = False
    attached_target = False
    try:
        if fg_tid and fg_tid != cur_tid:
            attached_fg = bool(user32.AttachThreadInput(cur_tid, fg_tid, True))
        if target_tid and target_tid != cur_tid:
            attached_target = bool(user32.AttachThreadInput(cur_tid, target_tid, True))

        user32.BringWindowToTop(hwnd)
        user32.SetForegroundWindow(hwnd)
        user32.SetFocus(hwnd)
    finally:
        if attached_target:
            user32.AttachThreadInput(cur_tid, target_tid, False)
        if attached_fg:
            user32.AttachThreadInput(cur_tid, fg_tid, False)

    return user32.GetForegroundWindow() == hwnd


def find_save_dialog_controls(dlg_hwnd: int | None) -> dict[str, object]:
    """Inspect a Win32 Save File As dialog via ctypes to locate the File name Edit box, Save button, and folder."""
    result: dict[str, object] = {
        "edit_hwnd": None,
        "edit_rect": None,
        "save_btn_hwnd": None,
        "save_btn_rect": None,
        "current_folder": "",
    }
    if not dlg_hwnd:
        return result
    try:
        dlg_int = int(dlg_hwnd)
        if not user32.IsWindow(dlg_int):
            return result
    except Exception:
        return result

    dlg_rect = get_window_rect(dlg_int)
    if not dlg_rect:
        return result
    _dl, dt, _dr, db = dlg_rect
    mid_y = dt + max(1, (db - dt) // 2)

    edit_candidates: list[tuple[int, int, int, tuple[int, int, int, int]]] = []
    save_candidates: list[tuple[int, int, tuple[int, int, int, int]]] = []
    folders: list[str] = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def child_cb(child_hwnd, _lparam):
        try:
            ch = int(child_hwnd)
            if not user32.IsWindowVisible(ch):
                return True
            rect = get_window_rect(ch)
            if not rect:
                return True
            cl, ct, cr, _cb = rect
            cls = _get_window_class_name(ch)

            if cls == "edit" and ct >= mid_y:
                ctrl_id = int(user32.GetDlgCtrlID(ch))
                p_hwnd = user32.GetParent(ch)
                p_id = int(user32.GetDlgCtrlID(p_hwnd)) if p_hwnd else 0
                gp_hwnd = user32.GetParent(p_hwnd) if p_hwnd else 0
                gp_id = int(user32.GetDlgCtrlID(gp_hwnd)) if gp_hwnd else 0
                rank = 2 if (ctrl_id in (1148, 1152) or p_id == 1148 or gp_id == 1148) else 1
                edit_candidates.append((rank, cr - cl, ch, rect))
            elif cls == "button" and ct >= mid_y:
                ctrl_id = int(user32.GetDlgCtrlID(ch))
                txt = (read_control_text_win32(ch) or get_window_title(ch)).replace("&", "").strip().lower()
                rank = 0
                if ctrl_id == 1 and "save" in txt:
                    rank = 3
                elif txt == "save":
                    rank = 2
                elif ctrl_id == 1:
                    rank = 1
                if rank:
                    save_candidates.append((rank, ch, rect))
            elif cls == "toolbarwindow32" and ct < mid_y:
                txt = (get_window_title(ch) or read_control_text_win32(ch)).strip()
                if txt.lower().startswith("address:"):
                    after_colon = txt.split(":", 1)[1].strip()
                    if after_colon:
                        folders.append(after_colon)
        except Exception:
            pass
        return True

    try:
        user32.EnumChildWindows(dlg_int, child_cb, 0)
    except Exception:
        pass

    if edit_candidates:
        edit_candidates.sort(key=lambda item: (item[0], item[1]), reverse=True)
        result["edit_hwnd"] = edit_candidates[0][2]
        result["edit_rect"] = edit_candidates[0][3]
    if save_candidates:
        save_candidates.sort(key=lambda item: item[0], reverse=True)
        result["save_btn_hwnd"] = save_candidates[0][1]
        result["save_btn_rect"] = save_candidates[0][2]
    if folders:
        result["current_folder"] = folders[0]
    return result


def focus_window_by_regex(title_regex: str) -> str | None:
    if not title_regex:
        return None
    pattern = re.compile(title_regex, re.IGNORECASE)
    found: list[tuple[int, str]] = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def enum_cb(hwnd, _lparam):
        if user32.IsWindowVisible(hwnd):
            title = get_window_title(hwnd)
            if title and not _should_skip_window(int(hwnd), title):
                if pattern.search(title):
                    found.append((int(hwnd), title))
                    return False
        return True

    user32.EnumWindows(enum_cb, 0)
    if not found:
        return None

    hwnd, title = found[0]
    bring_window_to_front(hwnd)
    return title


def detect_erp_state(
    window_regex: str = ".*ERP Desktop App.*",
    target_period_tag: str = "Oct-2026",
    ignore_hwnd: int | None = None,
) -> dict:
    pattern = re.compile(window_regex or ".*ERP Desktop App.*", re.IGNORECASE)
    matched: list[tuple[int, str]] = []

    fg_hwnd = user32.GetForegroundWindow()
    if fg_hwnd and user32.IsWindowVisible(fg_hwnd):
        fg_title = get_window_title(fg_hwnd)
        if fg_title and not _should_skip_window(int(fg_hwnd), fg_title, ignore_hwnd) and pattern.search(fg_title):
            matched.append((int(fg_hwnd), fg_title))

    if not matched:
        @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        def enum_cb(hwnd, _lparam):
            if user32.IsWindowVisible(hwnd):
                title = get_window_title(hwnd)
                if title and not _should_skip_window(int(hwnd), title, ignore_hwnd):
                    if pattern.search(title):
                        matched.append((int(hwnd), title))
                        return False
            return True

        user32.EnumWindows(enum_cb, 0)

    if not matched:
        return {
            "running": False,
            "logged_in": False,
            "period_set": False,
            "not_responding": False,
            "title": "",
            "hwnd": None,
        }

    hwnd, title = matched[0]
    logged_in = bool(re.search(r"\[\s*\d+\s*-\s*[^\]]+\]", title))
    period_tag = (target_period_tag or "").strip().strip("[]").strip().lower()
    period_set = bool(logged_in and period_tag and f"[{period_tag}]" in title.lower())
    not_responding = not is_window_responding(hwnd, title)

    return {
        "running": True,
        "logged_in": logged_in,
        "period_set": period_set,
        "not_responding": not_responding,
        "title": title,
        "hwnd": hwnd,
    }


def classify_section(step: dict) -> str:
    ts = (step.get("task_section") or "").strip()
    if ts in GrabberMonitorGUI.SECTIONS:
        return ts

    note = (step.get("note") or "").lower()
    win = (step.get("window") or "").lower()
    act = (step.get("action") or "").lower()
    txt = (step.get("text") or "").lower()
    step_num = int(step.get("step", 0) or 0)

    if ts == "2/3. Period, Company & Nav":
        if "period" in note or step.get("skip_if_period_set"):
            return "2. Set Period"
        return "3. Company & Nav"

    if step.get("skip_if_logged_in") or "logon" in win or (1 <= step_num <= 8 and act not in ("set_save_folder", "save_export_file") and "period" not in note):
        return "1. Login & Auth"
    if step.get("skip_if_period_set") or "period" in note or "set period" in win:
        return "2. Set Period"
    if act in ("set_save_folder", "save_export_file") or "save" in win or step.get("verify_export") is True:
        return "5. Export & Save File"
    if "preview" in win and act == "click":
        return "6. Close Preview"
    if "profit & loss" in win or "cash flow" in txt or "cash flow" in note or "preview" in note:
        return "4. Report & Preview"
    return "3. Company & Nav"


def resolve_step_text(template: str, runtime_vars: dict[str, str]) -> str:
    if not template:
        return ""

    def _repl(match: re.Match) -> str:
        key = match.group(1)
        if key in runtime_vars:
            return str(runtime_vars[key])
        return match.group(0)

    return re.sub(r"\{\{(\w+)\}\}", _repl, str(template))


def is_secret_step(step: dict) -> bool:
    if step.get("secret"):
        return True
    txt = str(step.get("text") or "")
    return "{{password}}" in txt


def _is_number(val) -> bool:
    return isinstance(val, (int, float)) and not isinstance(val, bool)


def is_non_erp_window(title: str) -> bool:
    t = (title or "").strip().lower()
    if not t:
        return False
    return any(kw in t for kw in NON_ERP_WINDOW_KEYWORDS)


def _normalize_hotkey(raw) -> list[str]:
    if isinstance(raw, list):
        return [str(k).strip().lower() for k in raw if str(k).strip()]
    if isinstance(raw, str):
        return [p.strip().lower() for p in re.split(r"[+\s,]+", raw.strip()) if p.strip()]
    return []


def compute_period_context(year: int, month: int) -> dict[str, str]:
    if isinstance(year, bool) or not isinstance(year, int) or not (1900 <= year <= 2100):
        raise ValueError(f"Invalid period_year '{year}'; expected an integer between 1900 and 2100.")
    if isinstance(month, bool) or not isinstance(month, int) or not (1 <= month <= 12):
        raise ValueError(f"Invalid period_month '{month}'; expected an integer between 1 and 12.")

    _, last_day = calendar.monthrange(year, month)
    mon_abbr = calendar.month_abbr[month]
    mon_full = calendar.month_name[month]
    tag = f"{mon_abbr}-{year:04d}"
    fiscal_year_start = year if month >= 7 else year - 1
    return {
        "period_year": f"{year:04d}",
        "period_month": f"{month:02d}",
        "period_month_name": mon_abbr,
        "period_month_full": mon_full,
        "period_label": f"{mon_abbr} {year:04d}",
        "period_range_label": f"{mon_full}-{year:04d} To {mon_full}-{year:04d}",
        "period_tag": tag,
        "period_title_tag": f"[{tag}]",
        "target_period_tag": tag,
        "period_fy_year_option": f"Jul 1 {fiscal_year_start:04d}",
        "period_month_option": f"{mon_abbr} 1 {year:04d}",
        "date_from": f"01/{month:02d}/{year:04d}",
        "date_to": f"{last_day:02d}/{month:02d}/{year:04d}",
    }


def parse_period_tag_string(raw: str) -> tuple[int, int] | None:
    tag = str(raw or "").strip()
    if not tag:
        return None
    abbr_map = {calendar.month_abbr[i].lower(): i for i in range(1, 13)}
    match = re.match(r"^\[?\s*([A-Za-z]{3})(?:[-\s]+(?:\d{1,2}[,\s-]+)?)(\d{4})\s*\]?$", tag)
    if not match:
        return None
    mon_str, yr_str = match.group(1).lower(), match.group(2)
    if mon_str not in abbr_map:
        return None
    yi = int(yr_str)
    mi = abbr_map[mon_str]
    if 1900 <= yi <= 2100:
        return (yi, mi)
    return None


def parse_period_from_config(cfg: dict) -> tuple[int, int]:
    y = cfg.get("period_year")
    m = cfg.get("period_month")
    if y is not None and m is not None and not isinstance(y, bool) and not isinstance(m, bool):
        try:
            yi, mi = int(y), int(m)
            compute_period_context(yi, mi)
            return (yi, mi)
        except (TypeError, ValueError):
            pass

    for key in ("period_tag", "target_period_tag", "period_title_tag", "period_month_option", "period_label"):
        parsed = parse_period_tag_string(str(cfg.get(key) or ""))
        if parsed is not None:
            return parsed

    return (DEFAULT_PERIOD_YEAR, DEFAULT_PERIOD_MONTH)


def sync_config_period_fields(cfg: dict, period_ctx: dict[str, str]) -> dict:
    cfg["period_year"] = int(period_ctx["period_year"])
    cfg["period_month"] = int(period_ctx["period_month"])
    cfg["period_label"] = period_ctx["period_label"]
    cfg["period_tag"] = period_ctx["period_tag"]
    cfg["period_title_tag"] = period_ctx["period_title_tag"]
    cfg["target_period_tag"] = period_ctx["target_period_tag"]
    cfg["period_fy_year_option"] = period_ctx["period_fy_year_option"]
    cfg["period_month_option"] = period_ctx["period_month_option"]
    cfg["date_from"] = period_ctx["date_from"]
    cfg["date_to"] = period_ctx["date_to"]
    return cfg


def compute_company_context(company_name: str = "", company_code: str = "") -> dict[str, str]:
    name = str(company_name or "").strip()
    code = str(company_code or "").strip()
    title_code = code.zfill(2) if (code.isdigit() and len(code) < 2) else code
    if code and name:
        title = f"{title_code} - {name}"
    elif name:
        title = name
    elif code:
        title = f"[{title_code} -"
    else:
        title = "ERP Desktop App"
    return {
        "company_name": name,
        "company_code": code,
        "company_title": title,
    }


def sync_config_company_fields(cfg: dict, company_ctx: dict[str, str]) -> dict:
    cfg["company_name"] = company_ctx["company_name"]
    cfg["company_code"] = company_ctx["company_code"]
    cfg["company_title"] = company_ctx["company_title"]
    return cfg


def sanitize_save_filename(name: str, default_ext: str = ".xls") -> str:
    """Remove quotes/directory parts from an export filename and ensure extension."""
    cleaned = str(name or "").replace('"', "").replace("'", "").strip()
    if not cleaned:
        return ""
    cleaned = os.path.basename(cleaned).strip()
    if not cleaned:
        return ""
    if default_ext and not os.path.splitext(cleaned)[1]:
        cleaned += default_ext
    return cleaned


def sanitize_save_folder(folder: str) -> str:
    """Strip stray surrounding quotes from a target folder path and normalize it."""
    cleaned = str(folder or "").strip().strip('"').strip("'").strip()
    if not cleaned:
        return ""
    return os.path.normpath(cleaned)


def resolve_output_folder(raw_folder: str, base_dir: str | None = None) -> str:
    cleaned = sanitize_save_folder(raw_folder)
    if not cleaned:
        return ""
    expanded = os.path.expanduser(os.path.expandvars(cleaned))
    if os.path.isabs(expanded):
        return os.path.normpath(expanded)
    base = os.path.abspath(base_dir or resolve_base_dir())
    return os.path.normpath(os.path.join(base, expanded))


def default_portable_output_folder(base_dir: str | None = None) -> str:
    base = os.path.abspath(base_dir or resolve_base_dir())
    return os.path.normpath(os.path.join(base, "Exports"))


def resolve_existing_browse_dir(raw_path: str, base_dir: str | None = None) -> str:
    cur = resolve_output_folder(raw_path, base_dir=base_dir)
    while cur:
        if os.path.isdir(cur):
            return cur
        parent = os.path.dirname(cur)
        if not parent or parent == cur:
            break
        cur = parent
    for fallback in (base_dir or resolve_base_dir(), os.path.expanduser("~"), os.getcwd()):
        if fallback and os.path.isdir(fallback):
            return os.path.normpath(fallback)
    return os.getcwd()


def ensure_output_folder_writable(folder_path: str, base_dir: str | None = None) -> tuple[bool, str, str]:
    resolved = resolve_output_folder(folder_path, base_dir=base_dir)
    if not resolved:
        return (False, "", "'output_folder' must be a non-empty directory path.")
    if os.path.isfile(resolved):
        return (False, resolved, f"Output folder path points to an existing file: '{resolved}'.")
    drive, _ = os.path.splitdrive(resolved)
    if drive and not drive.startswith("\\\\") and not os.path.exists(drive + os.sep):
        return (False, resolved, f"Output folder drive '{drive}' is not available on this PC: '{resolved}'.")
    probe_created = False
    probe_path = os.path.join(resolved, f".cf_write_probe_{os.getpid()}_{threading.get_ident()}.tmp")
    try:
        os.makedirs(resolved, exist_ok=True)
        with open(probe_path, "wb") as pf:
            probe_created = True
            pf.write(b"ok")
    except OSError as exc:
        return (False, resolved, f"Output folder '{resolved}' is not creatable or writable: {exc}")
    finally:
        if probe_created:
            try:
                os.remove(probe_path)
            except OSError:
                pass
    return (True, resolved, "")


def normalize_export_filename(name: str, default_ext: str = ".xls") -> str:
    return sanitize_save_filename(name, default_ext=default_ext)


def compute_export_context(export_filename: str = "") -> dict[str, str]:
    fn = normalize_export_filename(export_filename) or DEFAULT_EXPORT_FILENAME
    return {
        "export_filename": fn,
        "target_filename": fn,
        "export_stem": os.path.splitext(fn)[0],
    }


def compute_batch_job_context(job: dict, index: int = 1) -> dict[str, str]:
    comp_ctx = compute_company_context(
        str(job.get("company_name") or ""),
        str(job.get("company_code") or ""),
    )
    raw_fn = str(
        job.get("target_filename") or job.get("export_filename") or job.get("expected_filename") or ""
    ).strip()
    exp_ctx = compute_export_context(raw_fn)
    rep_type = str(job.get("report_type") or "sub_business_wise").strip() or "sub_business_wise"
    job_id = str(job.get("id") or f"job_{index}").strip()
    suffix = str(job.get("filename_suffix") or "").strip()
    return {
        **comp_ctx,
        **exp_ctx,
        "report_type": rep_type,
        "report_template": resolve_report_template_key(rep_type),
        "filename_suffix": suffix,
        "job_id": job_id,
        "job_index": str(index),
    }


def parse_batch_job_selection(spec: str, total_jobs: int) -> list[int]:
    """Parse 1-based batch job selection like '1-3,7' into ordered unique 1-based indices."""
    s = str(spec or "").strip()
    if total_jobs <= 0:
        if not s or s.lower() in ("all", "*"):
            return []
        raise ValueError(f"Batch job selection '{s}' cannot be resolved when batch_jobs is empty.")
    if not s or s.lower() in ("all", "*"):
        return list(range(1, total_jobs + 1))

    selected: list[int] = []
    seen: set[int] = set()
    for raw_part in s.split(","):
        part = raw_part.strip()
        if not part:
            raise ValueError(f"Empty token in batch job selection '{s}'.")
        if "-" in part:
            bounds = [b.strip() for b in part.split("-")]
            if len(bounds) != 2 or not bounds[0] or not bounds[1]:
                raise ValueError(f"Invalid range '{part}' in batch job selection '{s}'.")
            try:
                start_idx = int(bounds[0])
                end_idx = int(bounds[1])
            except ValueError as ve:
                raise ValueError(f"Non-numeric range '{part}' in batch job selection '{s}'.") from ve
            if start_idx < 1 or end_idx > total_jobs or start_idx > end_idx:
                raise ValueError(
                    f"Range '{part}' out of bounds 1..{total_jobs} in batch job selection '{s}'."
                )
            for idx in range(start_idx, end_idx + 1):
                if idx not in seen:
                    seen.add(idx)
                    selected.append(idx)
        else:
            try:
                idx = int(part)
            except ValueError as ve:
                raise ValueError(f"Non-numeric index '{part}' in batch job selection '{s}'.") from ve
            if idx < 1 or idx > total_jobs:
                raise ValueError(
                    f"Job index {idx} out of bounds 1..{total_jobs} in batch job selection '{s}'."
                )
            if idx not in seen:
                seen.add(idx)
                selected.append(idx)
    return selected


def _fallback_template_steps(template_name: str, cfg: dict) -> list[dict]:
    steps = [s for s in (cfg.get("steps") or []) if isinstance(s, dict) and s.get("enabled", True)]
    if template_name == "set_company":
        out: list[dict] = []
        in_set_company = False
        for s in steps:
            if classify_section(s) != "3. Company & Nav":
                if in_set_company:
                    break
                continue
            in_set_company = True
            out.append(copy.deepcopy(s))
            if "{{company_title}}" in str(s.get("expect_title_contains") or ""):
                break
        return out

    if template_name == "sub_business_wise":
        out = []
        started = False
        for s in steps:
            sec = classify_section(s)
            if not started:
                if sec == "3. Company & Nav" and "accounts" in str(s.get("note") or "").lower():
                    started = True
                    out.append(copy.deepcopy(s))
                continue
            out.append(copy.deepcopy(s))
        return out

    return []


def expand_batch_job_steps(job: dict, cfg: dict, skip_set_company: bool = False) -> list[dict]:
    templates = cfg.get("report_templates") or {}
    expanded: list[dict] = []

    if not skip_set_company and not job.get("skip_set_company"):
        set_co_tpl = templates.get("set_company")
        set_co_steps = [copy.deepcopy(s) for s in set_co_tpl] if isinstance(set_co_tpl, list) else _fallback_template_steps("set_company", cfg)
        for s in set_co_steps:
            if isinstance(s, dict) and s.get("enabled", True):
                expanded.append(s)

    if isinstance(job.get("steps"), list):
        rep_steps = [copy.deepcopy(s) for s in job["steps"]]
    else:
        rep_type = str(job.get("report_type") or "sub_business_wise").strip() or "sub_business_wise"
        tpl_key = resolve_report_template_key(rep_type, templates if isinstance(templates, dict) else None)
        rep_tpl = templates.get(tpl_key)
        rep_steps = [copy.deepcopy(s) for s in rep_tpl] if isinstance(rep_tpl, list) else _fallback_template_steps(tpl_key, cfg)

    for s in rep_steps:
        if isinstance(s, dict) and s.get("enabled", True):
            expanded.append(s)

    return expanded


def normalize_dropdown_text(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "").strip().lower())


def dropdown_option_matches(candidate: str, target: str) -> bool:
    c_norm = normalize_dropdown_text(candidate)
    t_norm = normalize_dropdown_text(target)
    if not c_norm or not t_norm:
        return False
    if c_norm == t_norm:
        return True
    cp = parse_period_tag_string(candidate)
    tp = parse_period_tag_string(target)
    if cp is not None and tp is not None:
        return cp == tp
    return False


def compute_dropdown_period_delta(current_text: str, target_text: str, dropdown_kind: str = "") -> int | None:
    cp = parse_period_tag_string(current_text)
    tp = parse_period_tag_string(target_text)
    if cp is None or tp is None:
        return None
    cy, cm = cp
    ty, tm = tp
    kind = (dropdown_kind or "").strip().lower()
    if kind == "year":
        return ty - cy
    if kind == "month":
        return (ty * 12 + tm) - (cy * 12 + cm)
    if (ty, tm) == (cy, cm):
        return 0
    return 1 if (ty, tm) > (cy, cm) else -1


def compute_fy_month_index(month: int) -> int:
    if isinstance(month, bool) or not isinstance(month, int) or not (1 <= month <= 12):
        raise ValueError(f"Invalid month '{month}'; expected integer 1..12.")
    return (month - 7) % 12


def compute_default_latest_fy_year(now: time.struct_time | None = None) -> int:
    lt = now if now is not None else time.localtime()
    return int(lt.tm_year if lt.tm_mon >= 7 else lt.tm_year - 1)


def compute_month_year_picker_steps(
    cur_year: int, cur_month: int, target_year: int, target_month: int
) -> tuple[str, int, str, int]:
    """Compute shortest circular month direction/steps (1..12) and year direction/steps."""
    fwd = (target_month - cur_month) % 12
    bwd = (cur_month - target_month) % 12
    if bwd <= fwd:
        m_dir, m_steps = "down", bwd
    else:
        m_dir, m_steps = "up", fwd
    y_diff = target_year - cur_year
    y_dir = "up" if y_diff >= 0 else "down"
    y_steps = abs(y_diff)
    return (m_dir, m_steps, y_dir, y_steps)


def _validate_step_list(steps: list, errors: list[str], prefix: str = "") -> None:
    for idx, st in enumerate(steps):
        if not isinstance(st, dict):
            errors.append(f"{prefix}Step at index {idx} must be a JSON object.")
            continue
        if not st.get("enabled", True):
            continue

        step_no = st.get("step", idx + 1)
        if st.get("needs_calibration") is True:
            errors.append(
                f"{prefix}Step {step_no} has 'needs_calibration: true' and must be calibrated before enabling."
            )

        act = (st.get("action") or "").strip().lower()
        if act not in VALID_ACTIONS:
            errors.append(f"{prefix}Step {step_no}: invalid action '{act}'. Expected one of {sorted(VALID_ACTIONS)}.")

        if st.get("delay_before") is not None:
            db = st.get("delay_before")
            if not _is_number(db) or float(db) < 0.0:
                errors.append(f"{prefix}Step {step_no}: 'delay_before' must be >= 0.")

        if st.get("timeout_seconds") is not None:
            ts = st.get("timeout_seconds")
            if not _is_number(ts) or float(ts) <= 0.0:
                errors.append(f"{prefix}Step {step_no}: 'timeout_seconds' must be > 0.")

        if st.get("confidence") is not None:
            sc = st.get("confidence")
            if not _is_number(sc) or not (0.0 < float(sc) <= 1.0):
                errors.append(f"{prefix}Step {step_no}: 'confidence' must be in (0.0, 1.0].")

        if act == "click":
            has_img = bool(str(st.get("target_image") or "").strip())
            has_rel = (
                _is_number(st.get("rel_x"))
                and _is_number(st.get("rel_y"))
                and 0.0 <= float(st["rel_x"]) <= 1.0
                and 0.0 <= float(st["rel_y"]) <= 1.0
            )
            has_abs = _is_number(st.get("x")) and _is_number(st.get("y"))
            if not (has_img or has_rel or has_abs):
                errors.append(
                    f"{prefix}Step {step_no}: click requires 'target_image', valid 'rel_x'/'rel_y' in [0,1], or numeric 'x'/'y'."
                )
        elif act == "type_text":
            if st.get("input_mode") is not None and st.get("input_mode") not in ("clipboard", "keyboard"):
                errors.append(f"{prefix}Step {step_no}: 'input_mode' must be 'clipboard' or 'keyboard'.")
            if st.get("type_interval") is not None:
                ti = st.get("type_interval")
                if not _is_number(ti) or float(ti) < 0.0:
                    errors.append(f"{prefix}Step {step_no}: 'type_interval' must be >= 0.")
        elif act == "key":
            if not str(st.get("key") or "").strip():
                errors.append(f"{prefix}Step {step_no}: key action requires a non-empty 'key'.")
        elif act == "hotkey":
            keys = _normalize_hotkey(st.get("keys") if st.get("keys") is not None else st.get("key"))
            if not keys:
                errors.append(f"{prefix}Step {step_no}: hotkey action requires a non-empty 'keys' list or 'key'.")
        elif act == "save_export_file":
            if not (str(st.get("expected_filename") or "").strip() or str(st.get("text") or "").strip()):
                errors.append(f"{prefix}Step {step_no}: save_export_file requires 'expected_filename' or 'text'.")
            sm = st.get("save_mode")
            if sm is not None and str(sm).strip().lower() not in ("", "replace", "suffix"):
                errors.append(f"{prefix}Step {step_no}: 'save_mode' must be 'replace' or 'suffix'.")
        elif act == "select_dropdown_option":
            if not (str(st.get("text") or "").strip() or str(st.get("target_option") or "").strip()):
                errors.append(f"{prefix}Step {step_no}: select_dropdown_option requires a non-empty 'text' or 'target_option'.")
            kind = st.get("dropdown_kind")
            if kind is not None and str(kind).strip().lower() not in ("", "year", "month", "generic"):
                errors.append(
                    f"{prefix}Step {step_no}: 'dropdown_kind' must be 'year', 'month', or 'generic'."
                )
            if st.get("max_steps") is not None:
                ms = st.get("max_steps")
                if not _is_number(ms) or float(ms) < 1.0:
                    errors.append(f"{prefix}Step {step_no}: 'max_steps' must be >= 1.")
            has_x = st.get("x") is not None
            has_y = st.get("y") is not None
            if (has_x or has_y) and not (_is_number(st.get("x")) and _is_number(st.get("y"))):
                errors.append(f"{prefix}Step {step_no}: both 'x' and 'y' must be numeric when positioning is configured.")
        elif act == "set_date_picker":
            if not (str(st.get("text") or "").strip() or str(st.get("target_date") or "").strip()):
                errors.append(f"{prefix}Step {step_no}: set_date_picker requires a non-empty 'text' or 'target_date'.")
            if st.get("max_steps") is not None:
                ms = st.get("max_steps")
                if not _is_number(ms) or float(ms) < 1.0:
                    errors.append(f"{prefix}Step {step_no}: 'max_steps' must be >= 1.")
            has_x = st.get("x") is not None
            has_y = st.get("y") is not None
            if (has_x or has_y) and not (_is_number(st.get("x")) and _is_number(st.get("y"))):
                errors.append(f"{prefix}Step {step_no}: both 'x' and 'y' must be numeric when positioning is configured.")

        if st.get("fallback_hotkey") is not None:
            fb_keys = _normalize_hotkey(st.get("fallback_hotkey"))
            if not fb_keys:
                errors.append(f"{prefix}Step {step_no}: 'fallback_hotkey' must be a non-empty list of keys or hotkey string.")


def validate_config(cfg: dict) -> list[str]:
    errors: list[str] = []
    if not isinstance(cfg, dict):
        return ["Configuration must be a JSON object."]

    if not str(cfg.get("output_folder") or "").strip():
        errors.append("'output_folder' must be a non-empty directory path.")

    for key, min_val in (
        ("speed_multiplier", 0.01),
        ("max_window_wait", 1.0),
        ("max_image_wait", 1.0),
        ("export_verify_timeout", 1.0),
    ):
        val = cfg.get(key)
        if val is not None:
            if not _is_number(val) or float(val) < min_val:
                errors.append(f"'{key}' must be a number >= {min_val}.")

    py = cfg.get("period_year")
    if py is not None:
        if isinstance(py, bool) or not isinstance(py, int) or not (1900 <= py <= 2100):
            errors.append("'period_year' must be an integer between 1900 and 2100.")

    pm = cfg.get("period_month")
    if pm is not None:
        if isinstance(pm, bool) or not isinstance(pm, int) or not (1 <= pm <= 12):
            errors.append("'period_month' must be an integer between 1 and 12.")

    conf = cfg.get("image_confidence", 0.85)
    if not _is_number(conf) or not (0.0 < float(conf) <= 1.0):
        errors.append("'image_confidence' must be in (0.0, 1.0].")

    if cfg.get("launch_if_missing") and not str(cfg.get("app_path") or "").strip():
        errors.append("'app_path' must be configured when 'launch_if_missing' is enabled.")

    steps = cfg.get("steps")
    if not isinstance(steps, list) or len(steps) == 0:
        errors.append("'steps' must be a non-empty JSON array.")
        return errors

    _validate_step_list(steps, errors)

    templates = cfg.get("report_templates")
    if templates is not None:
        if not isinstance(templates, dict):
            errors.append("'report_templates' must be a JSON object mapping template names to step arrays.")
        else:
            for tpl_name, tpl_steps in templates.items():
                if not isinstance(tpl_steps, list) or len(tpl_steps) == 0:
                    errors.append(f"Template '{tpl_name}' must be a non-empty array of steps.")
                else:
                    _validate_step_list(tpl_steps, errors, prefix=f"Template '{tpl_name}' ")

    batch_jobs = cfg.get("batch_jobs")
    if batch_jobs is not None:
        if not isinstance(batch_jobs, list):
            errors.append("'batch_jobs' must be a JSON array of job objects.")
        else:
            enabled_count = 0
            tpl_map = templates if isinstance(templates, dict) else {}
            for j_idx, job in enumerate(batch_jobs):
                if not isinstance(job, dict):
                    errors.append(f"Batch job at index {j_idx} must be a JSON object.")
                    continue
                if not job.get("enabled", True):
                    continue
                enabled_count += 1
                jid = str(job.get("id") or f"job_{j_idx + 1}")
                if not (str(job.get("company_name") or "").strip() or str(job.get("company_code") or "").strip()):
                    errors.append(f"Batch job '{jid}' requires non-empty 'company_name' or 'company_code'.")
                if not (
                    str(job.get("target_filename") or "").strip()
                    or str(job.get("export_filename") or "").strip()
                    or str(job.get("expected_filename") or "").strip()
                ):
                    errors.append(f"Batch job '{jid}' requires non-empty 'target_filename' or 'export_filename'.")
                if job.get("steps") is not None:
                    if not isinstance(job["steps"], list) or len(job["steps"]) == 0:
                        errors.append(f"Batch job '{jid}' 'steps' must be a non-empty array.")
                    else:
                        _validate_step_list(job["steps"], errors, prefix=f"Batch job '{jid}' ")
                else:
                    rep_type = str(job.get("report_type") or "sub_business_wise").strip() or "sub_business_wise"
                    tpl_key = resolve_report_template_key(rep_type, tpl_map)
                    if tpl_key not in tpl_map and tpl_key != "sub_business_wise":
                        errors.append(
                            f"Batch job '{jid}': unknown 'report_type' '{rep_type}' (not defined in 'report_templates')."
                        )
            sel_spec = str(cfg.get("batch_job_selection") or "").strip()
            if sel_spec:
                try:
                    sel_indices = parse_batch_job_selection(sel_spec, len(batch_jobs))
                except ValueError as ve:
                    errors.append(str(ve))
                else:
                    sel_enabled = sum(
                        1
                        for idx in sel_indices
                        if isinstance(batch_jobs[idx - 1], dict) and batch_jobs[idx - 1].get("enabled", True)
                    )
                    if cfg.get("run_batch_mode") and sel_enabled == 0:
                        errors.append(
                            "'batch_jobs' must contain at least one enabled job within 'batch_job_selection' when 'run_batch_mode' is enabled."
                        )
            elif cfg.get("run_batch_mode") and enabled_count == 0:
                errors.append("'batch_jobs' must contain at least one enabled job when 'run_batch_mode' is enabled.")
    elif cfg.get("run_batch_mode"):
        errors.append("'batch_jobs' must be configured with at least one enabled job when 'run_batch_mode' is enabled.")
    elif str(cfg.get("batch_job_selection") or "").strip():
        errors.append("'batch_job_selection' requires 'batch_jobs' to be configured.")

    return errors


def _active_steps_for_preflight(cfg: dict, erp_state: dict | None = None) -> list[dict]:
    steps = [s for s in (cfg.get("steps") or []) if isinstance(s, dict) and s.get("enabled", True)]
    auto_skip = bool(cfg.get("auto_skip_login_and_period", True))
    logged_in = bool((erp_state or {}).get("logged_in"))
    period_set = bool((erp_state or {}).get("period_set"))
    skip_login = auto_skip and logged_in
    skip_period = auto_skip and period_set
    run_batch_mode = bool(cfg.get("run_batch_mode", False))

    active: list[dict] = []
    for st in steps:
        sec = classify_section(st)
        if run_batch_mode and sec not in ("1. Login & Auth", "2. Set Period"):
            continue
        if skip_login and (sec == "1. Login & Auth" or st.get("skip_if_logged_in")):
            continue
        if skip_period and (sec == "2. Set Period" or st.get("skip_if_period_set")):
            continue
        active.append(st)

    if run_batch_mode:
        all_jobs = [j for j in (cfg.get("batch_jobs") or []) if isinstance(j, dict)]
        sel_spec = str(cfg.get("batch_job_selection") or "").strip()
        try:
            selected_indices = parse_batch_job_selection(sel_spec, len(all_jobs))
        except ValueError:
            selected_indices = []
        for pos in selected_indices:
            job = all_jobs[pos - 1]
            if not job.get("enabled", True):
                continue
            for js in expand_batch_job_steps(job, cfg, skip_set_company=bool(job.get("skip_set_company"))):
                if isinstance(js, dict) and js.get("enabled", True):
                    active.append(js)
    return active


def run_preflight_checks(
    cfg: dict,
    credentials: dict | None = None,
    erp_state: dict | None = None,
    require_username: bool = True,
    base_dir: str | None = None,
) -> tuple[list[str], str]:
    errors = list(validate_config(cfg))
    resolved_out = ""
    raw_out = str(cfg.get("output_folder") or "").strip()
    if raw_out:
        ok_dir, resolved_out, dir_err = ensure_output_folder_writable(raw_out, base_dir=base_dir)
        if not ok_dir:
            errors.append(dir_err)

    if credentials is not None:
        username = str(credentials.get("username") or "").strip()
        password = str(credentials.get("password") or "")
    else:
        username = os.environ.get("ERP_USERNAME", "").strip() or DEFAULT_USERNAME
        password = os.environ.get("ERP_PASSWORD", "")

    active_steps = _active_steps_for_preflight(cfg, erp_state)
    needs_username = any("{{username}}" in str(st.get("text") or "") for st in active_steps)
    needs_password = any(
        "{{password}}" in str(st.get("text") or "")
        or (classify_section(st) == "1. Login & Auth" and st.get("secret") is True)
        for st in active_steps
    )
    if (require_username or needs_username) and not username:
        errors.append("Username is required. Enter Username in the GUI or set ERP_USERNAME.")
    if needs_password and not password:
        errors.append("Password is required when Login steps are active. Enter Password in the GUI or set ERP_PASSWORD.")

    if cfg.get("launch_if_missing") and not (erp_state or {}).get("running"):
        raw_app = str(cfg.get("app_path") or "").strip()
        if raw_app:
            resolved_app = os.path.expanduser(os.path.expandvars(raw_app.strip('"').strip("'")))
            if not os.path.exists(resolved_app) or os.path.isdir(resolved_app):
                errors.append(
                    f"Configured 'app_path' is not accessible: '{raw_app}' "
                    "(required because 'Launch if missing' is enabled and ERP Desktop App is not currently open)."
                )

    return (errors, resolved_out)


def snapshot_folder_files(folder: str) -> dict[str, tuple[float, int]]:
    if not folder or not os.path.isdir(folder):
        return {}
    snap: dict[str, tuple[float, int]] = {}
    for p in glob.glob(os.path.join(folder, "*")):
        if os.path.isfile(p):
            try:
                st = os.stat(p)
                snap[os.path.basename(p)] = (float(st.st_mtime), int(st.st_size))
            except OSError:
                pass
    return snap


def is_file_ready(path: str, stop_event: threading.Event | None = None, settle_sec: float = 0.35) -> bool:
    if not os.path.isfile(path):
        return False
    try:
        st1 = os.stat(path)
    except OSError:
        return False
    if st1.st_size <= 0:
        return False

    try:
        with open(path, "r+b"):
            pass
    except OSError:
        return False

    end = time.time() + max(0.0, settle_sec)
    while time.time() < end:
        if stop_event is not None and stop_event.is_set():
            raise InterruptedError("Stopped while verifying exported file.")
        time.sleep(0.05)

    try:
        st2 = os.stat(path)
    except OSError:
        return False

    if st2.st_size <= 0 or st2.st_size != st1.st_size or st2.st_mtime != st1.st_mtime:
        return False

    try:
        with open(path, "r+b"):
            pass
    except OSError:
        return False

    return True


def is_export_verify_step(step: dict, cfg: dict) -> bool:
    if step.get("verify_export") is True:
        return True
    if step.get("verify_export") is False:
        return False
    if not cfg.get("verify_save_file", True):
        return False
    act = (step.get("action") or "").lower()
    if act == "save_export_file":
        return True
    key = (step.get("key") or "").lower()
    win = (step.get("window") or "").lower()
    return act == "key" and key == "enter" and "save" in win


def confirm_overwrite_dialog_if_present(ignore_hwnd: int | None = None) -> bool:
    match = find_matching_window("Confirm Save As", ignore_hwnd=ignore_hwnd)
    if not match:
        return False
    hwnd, title = match
    if not is_window_responding(hwnd, title):
        return False
    bring_window_to_front(hwnd)
    time.sleep(0.15)
    pyautogui.hotkey("alt", "y")
    return True


def verify_export_completeness(
    folder: str,
    expected_files: list[str],
    run_start_snap: dict[str, tuple[float, int]],
    verified_files: set[str] | None = None,
) -> tuple[bool, list[str]]:
    verified_lower = {f.lower() for f in (verified_files or set())}
    missing_or_stale: list[str] = []

    for fname in expected_files:
        full_path = os.path.join(folder, fname)
        if not os.path.isfile(full_path):
            missing_or_stale.append(f"{fname} (missing)")
            continue
        try:
            st = os.stat(full_path)
        except OSError:
            missing_or_stale.append(f"{fname} (stat failed)")
            continue

        if st.st_size <= 0:
            missing_or_stale.append(f"{fname} (0 bytes)")
            continue

        prev = run_start_snap.get(fname)
        updated = (fname.lower() in verified_lower) or (prev is None) or (st.st_mtime > prev[0]) or (st.st_size != prev[1])
        if not updated:
            missing_or_stale.append(f"{fname} (not updated in this run)")

    return (len(missing_or_stale) == 0, missing_or_stale)


def resolve_click_coords(st: dict, hwnd: int | None, scale_click_xy: bool = True) -> tuple[int, int]:
    if scale_click_xy and st.get("rel_x") is not None and st.get("rel_y") is not None and hwnd:
        rx = float(st["rel_x"])
        ry = float(st["rel_y"])
        # Ignore clamped 0.0/1.0 edge ratios caused by DPI-scaled recordings
        if 0.0 < rx < 1.0 and 0.0 < ry < 1.0:
            rect = get_window_rect(hwnd)
            if rect:
                left, top, right, bottom = rect
                x = int(round(left + rx * (right - left)))
                y = int(round(top + ry * (bottom - top)))
                return (x, y)
    return (int(st["x"]), int(st["y"]))


def format_file_size(size_bytes: int | float | None) -> str:
    """Format a byte count into a human-readable B / KB / MB string."""
    if size_bytes is None:
        return ""
    n = max(0, int(size_bytes))
    if n < 1024:
        return f"{n:,} B"
    if n < 1024 * 1024:
        return f"{n / 1024.0:.1f} KB"
    return f"{n / (1024.0 * 1024.0):.2f} MB"


def collect_run_exported_files(
    output_folder: str,
    run_start_snap: dict[str, tuple[float, int]] | None,
    verified_files_ordered: list[str] | None,
    expected_files_ordered: list[str] | None = None,
    ext_filter: str = ".xls",
) -> list[tuple[str, int]]:
    """Reconcile step-verified exports with created/updated output folder files in job order."""
    post_snap = snapshot_folder_files(output_folder)
    start_lower = {k.lower(): v for k, v in (run_start_snap or {}).items()}
    post_lower = {k.lower(): (k, v[0], v[1]) for k, v in post_snap.items()}

    def _was_updated(fname_low: str) -> bool:
        entry = post_lower.get(fname_low)
        if entry is None or entry[2] <= 0:
            return False
        prev = start_lower.get(fname_low)
        return (prev is None) or (entry[1] > prev[0]) or (entry[2] != prev[1])

    result: list[tuple[str, int]] = []
    seen_lower: set[str] = set()

    for raw_name in verified_files_ordered or []:
        name = str(raw_name or "").strip()
        if not name:
            continue
        low = name.lower()
        if low in seen_lower:
            continue
        seen_lower.add(low)
        if low in post_lower:
            canonical_name, _, size_bytes = post_lower[low]
        else:
            canonical_name = name
            size_bytes = 0
            full_path = os.path.join(output_folder, name) if output_folder else ""
            if full_path and os.path.isfile(full_path):
                try:
                    size_bytes = int(os.path.getsize(full_path))
                except OSError:
                    size_bytes = 0
        result.append((canonical_name, max(0, int(size_bytes))))

    for raw_exp in expected_files_ordered or []:
        exp_name = str(raw_exp or "").strip()
        if not exp_name:
            continue
        low = exp_name.lower()
        if low in seen_lower:
            continue
        if _was_updated(low):
            actual_name, _, size_bytes = post_lower[low]
            seen_lower.add(low)
            result.append((actual_name, max(0, int(size_bytes))))

    ext_low = ext_filter.lower() if ext_filter else ""
    for fname in sorted(post_snap.keys(), key=lambda s: s.lower()):
        if fname.startswith("~$"):
            continue
        low = fname.lower()
        if low in seen_lower:
            continue
        if ext_low and not low.endswith(ext_low):
            continue
        if _was_updated(low):
            _, _, size_bytes = post_lower[low]
            seen_lower.add(low)
            result.append((fname, max(0, int(size_bytes))))

    return result


def format_completion_popup_message(
    period_ctx: dict,
    output_folder: str,
    exported_files: list,
    run_batch_mode: bool = False,
    expected_job_count: int | None = None,
) -> str:
    entries: list[tuple[str, int | None]] = []
    for item in exported_files or []:
        if isinstance(item, (tuple, list)) and len(item) >= 2:
            entries.append((str(item[0]), None if item[1] is None else max(0, int(item[1]))))
        else:
            entries.append((str(item), None))

    mode_label = "Batch Run" if run_batch_mode else "Workflow Run"
    period_summary = (
        f"{period_ctx.get('period_label', '')} {period_ctx.get('period_title_tag', '')} "
        f"({period_ctx.get('date_from', '')} -> {period_ctx.get('date_to', '')})"
    ).strip()
    lines = [
        f"{mode_label} completed cleanly with zero errors.",
        "",
        f"Period: {period_summary}",
        f"Output Folder: {output_folder}",
    ]
    if run_batch_mode and expected_job_count is not None:
        lines.append(f"Batch Jobs Completed: {expected_job_count}/{expected_job_count}")
    lines.append(f"Exported Files ({len(entries)}):")
    if entries:
        for idx, (fname, fsize) in enumerate(entries, 1):
            if fsize is not None:
                lines.append(f"  {idx}. {fname} ({format_file_size(fsize)})")
            else:
                lines.append(f"  {idx}. {fname}")
        if any(sz is not None for _, sz in entries):
            total_bytes = sum(sz for _, sz in entries if sz is not None)
            lines.append(f"Total Size: {format_file_size(total_bytes)}")
    else:
        lines.append("  (No new export files verified in this run)")
    return "\n".join(lines)


def format_error_popup_message(
    section: str | None,
    step_no,
    error: Exception | str,
    job_label: str = "",
) -> str:
    sec_text = (section or "Workflow").strip() or "Workflow"
    step_text = f"Step {step_no}" if step_no not in (None, "", "?") else "N/A"
    lines = [
        f"Section: {sec_text}",
        f"Step: {step_text}",
    ]
    if job_label:
        lines.append(f"Batch Job: {job_label}")
    lines.extend(["", f"Reason: {error}"])
    return "\n".join(lines)


class GrabberMonitorGUI:
    SECTIONS = [
        "1. Login & Auth",
        "2. Set Period",
        "3. Company & Nav",
        "4. Report & Preview",
        "5. Export & Save File",
        "6. Close Preview",
    ]

    def __init__(self, root: tk.Tk):
        self.root = root
        startup_cfg = DEFAULT_CONFIG if os.path.isfile(DEFAULT_CONFIG) else resolve_config_path()
        self.active_config_path = startup_cfg
        self.root.title(f"Cash Flow Grabber — {os.path.basename(self.active_config_path)}")
        self.root.geometry("980x850")

        self.stop_event = threading.Event()
        self.worker = None
        self.steps: list[dict] = []
        self.section_labels: dict[str, ttk.Label] = {}
        self.window_regex = ".*ERP Desktop App.*"
        self.app_path = DEFAULT_APP_PATH
        self.launch_if_missing = False
        self.maximize_erp_window = True
        self.auto_skip_login_and_period = True
        self.auto_confirm_overwrite = True
        self.scale_click_xy = False
        self.speed_multiplier = 1.0
        self.max_window_wait = 25.0
        self.max_image_wait = 30.0
        self.image_confidence = 0.85
        self.export_verify_timeout = 15.0
        self.strict_window_check = True
        self.verify_save_file = True
        self.export_filename = DEFAULT_EXPORT_FILENAME
        self.enforce_full_sop_manifest = False
        self.sop_expected_exports: list[str] = list(SOP_EXPECTED_EXPORTS)
        self._gui_period_version = 0
        self.active_period_ctx = compute_period_context(DEFAULT_PERIOD_YEAR, DEFAULT_PERIOD_MONTH)
        self._gui_company_version = 0
        self.active_company_ctx = compute_company_context("", "")
        self.batch_jobs: list[dict] = []
        self.report_templates: dict[str, list[dict]] = {}
        self._ui_thread_id = threading.get_ident()
        self._ui_queue: queue.Queue = queue.Queue()
        self._own_hwnd: int | None = None
        self.batch_job_vars: list[tk.BooleanVar] = []
        self.batch_job_checks: list[ttk.Checkbutton] = []
        self._syncing_batch_vars = False

        self.build_ui()
        if os.path.isfile(startup_cfg):
            self.load_config_file(startup_cfg, default_all_batch_enabled=True)
            if os.path.basename(startup_cfg).lower() == "config.example.json":
                local_cfg = os.path.join(os.path.dirname(startup_cfg), "grabber_config.json")
                self.active_config_path = local_cfg
                self.root.title(f"Cash Flow Grabber — {os.path.basename(local_cfg)}")
        self._own_hwnd = self._get_own_hwnd()
        self._schedule_ui_queue_pump()

    def build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # Top Settings
        frm_top = ttk.LabelFrame(self.root, text="Settings & Run Parameters")
        frm_top.pack(fill="x", **pad)
        frm_top.columnconfigure(1, weight=1)
        frm_top.columnconfigure(3, weight=1)

        ttk.Label(frm_top, text="Output Folder:").grid(row=0, column=0, sticky="w", padx=6, pady=4)
        self.var_out = tk.StringVar(value=default_portable_output_folder())
        ttk.Entry(frm_top, textvariable=self.var_out, width=52).grid(row=0, column=1, columnspan=3, sticky="we", padx=4)
        ttk.Button(frm_top, text="Browse...", command=self.browse_out).grid(row=0, column=4, padx=4)

        ttk.Label(frm_top, text="App Path:").grid(row=1, column=0, sticky="w", padx=6, pady=4)
        self.var_app_path = tk.StringVar(value=DEFAULT_APP_PATH)
        ttk.Entry(frm_top, textvariable=self.var_app_path, width=52).grid(row=1, column=1, columnspan=3, sticky="we", padx=4)
        ttk.Button(frm_top, text="Browse...", command=self.browse_app).grid(row=1, column=4, padx=4)

        self.var_launch_missing = tk.BooleanVar(value=False)
        ttk.Checkbutton(frm_top, text="Launch if missing", variable=self.var_launch_missing).grid(
            row=1, column=5, sticky="w", padx=4, pady=4
        )

        ttk.Label(frm_top, text="Period Year:").grid(row=2, column=0, sticky="w", padx=6, pady=4)
        self.var_period_year = tk.StringVar(value=str(DEFAULT_PERIOD_YEAR))
        self.ent_period_year = ttk.Entry(frm_top, textvariable=self.var_period_year, width=9)
        self.ent_period_year.grid(row=2, column=1, sticky="w", padx=4)

        ttk.Label(frm_top, text="Period Month:").grid(row=2, column=2, sticky="e", padx=4, pady=4)
        self.var_period_month = tk.StringVar(value=f"{DEFAULT_PERIOD_MONTH:02d}")
        self.cmb_period_month = ttk.Combobox(
            frm_top,
            textvariable=self.var_period_month,
            values=[f"{m:02d}" for m in range(1, 13)],
            width=6,
            state="readonly",
        )
        self.cmb_period_month.grid(row=2, column=3, sticky="w", padx=4)

        self.var_period_tag = tk.StringVar(
            value=compute_period_context(DEFAULT_PERIOD_YEAR, DEFAULT_PERIOD_MONTH)["period_tag"]
        )
        self.var_period_preview = tk.StringVar(value="")
        ttk.Label(frm_top, textvariable=self.var_period_preview, foreground="#0369a1", font=("Segoe UI", 9, "bold")).grid(
            row=2, column=4, columnspan=2, sticky="w", padx=4, pady=4
        )
        self.var_period_year.trace_add("write", self._update_period_preview)
        self.var_period_month.trace_add("write", self._update_period_preview)
        self.ent_period_year.bind("<FocusOut>", self._update_period_preview)
        self.ent_period_year.bind("<Return>", self._update_period_preview)
        self.cmb_period_month.bind("<<ComboboxSelected>>", self._update_period_preview)
        self._update_period_preview()

        ttk.Label(frm_top, text="Username:").grid(row=3, column=0, sticky="w", padx=6, pady=4)
        self.var_username = tk.StringVar(value=os.environ.get("ERP_USERNAME", "").strip() or DEFAULT_USERNAME)
        ttk.Entry(frm_top, textvariable=self.var_username, width=20).grid(row=3, column=1, sticky="w", padx=4)

        ttk.Label(frm_top, text="Password:").grid(row=3, column=2, sticky="e", padx=4, pady=4)
        self.var_password = tk.StringVar(value=os.environ.get("ERP_PASSWORD", ""))
        ttk.Entry(frm_top, textvariable=self.var_password, width=20, show="*").grid(row=3, column=3, sticky="w", padx=4)

        self.var_run_batch = tk.BooleanVar(value=False)
        ttk.Checkbutton(frm_top, text="Run Batch Jobs", variable=self.var_run_batch).grid(
            row=4, column=0, columnspan=2, sticky="w", padx=6, pady=4
        )

        ttk.Label(frm_top, text="Subset:").grid(row=4, column=2, sticky="e", padx=4, pady=4)
        self.var_batch_selection = tk.StringVar(value="")
        self.ent_batch_selection = ttk.Entry(frm_top, textvariable=self.var_batch_selection, width=14)
        self.ent_batch_selection.grid(row=4, column=3, sticky="w", padx=4)

        self.var_batch_summary = tk.StringVar(value="Batch: 0/0 jobs enabled")
        ttk.Label(frm_top, textvariable=self.var_batch_summary, foreground="#0369a1", font=("Segoe UI", 9, "bold")).grid(
            row=4, column=4, sticky="w", padx=4, pady=4
        )
        ttk.Label(frm_top, text="(e.g. 1-3,7; blank = all)", foreground="#475569").grid(
            row=4, column=5, sticky="w", padx=4, pady=4
        )
        self.var_batch_selection.trace_add("write", self._update_batch_summary)
        self.ent_batch_selection.bind("<FocusOut>", self._update_batch_summary)
        self.ent_batch_selection.bind("<Return>", self._update_batch_summary)

        # Batch Jobs Scrollable Checkbox List + ALL Toggle
        frm_jobs = ttk.LabelFrame(self.root, text="Batch Jobs")
        frm_jobs.pack(fill="x", **pad)

        frm_jobs_hdr = ttk.Frame(frm_jobs)
        frm_jobs_hdr.pack(fill="x", padx=6, pady=(4, 2))
        self.var_batch_all = tk.BooleanVar(master=self.root, value=True)
        self.chk_batch_all = ttk.Checkbutton(
            frm_jobs_hdr, text="ALL", variable=self.var_batch_all
        )
        self.chk_batch_all.pack(side="left", padx=(2, 10))
        self.var_batch_all.trace_add("write", self._on_batch_all_toggle)
        ttk.Label(
            frm_jobs_hdr,
            text="Toggle all or individual batch jobs (combines with Subset filter)",
            foreground="#475569",
        ).pack(side="left")

        frm_jobs_scroll = ttk.Frame(frm_jobs)
        frm_jobs_scroll.pack(fill="x", padx=6, pady=(2, 6))
        self.canvas_batch_jobs = tk.Canvas(
            frm_jobs_scroll,
            height=130,
            highlightthickness=1,
            highlightbackground="#cbd5e1",
            borderwidth=0,
        )
        self.canvas_batch_jobs.pack(side="left", fill="both", expand=True)
        self.scroll_batch_jobs = ttk.Scrollbar(
            frm_jobs_scroll, orient="vertical", command=self.canvas_batch_jobs.yview
        )
        self.scroll_batch_jobs.pack(side="right", fill="y")
        self.canvas_batch_jobs.configure(yscrollcommand=self.scroll_batch_jobs.set)

        self.frm_batch_jobs_list = ttk.Frame(self.canvas_batch_jobs)
        self._batch_jobs_canvas_win = self.canvas_batch_jobs.create_window(
            (0, 0), window=self.frm_batch_jobs_list, anchor="nw"
        )
        self.frm_batch_jobs_list.bind(
            "<Configure>",
            lambda _e: self.canvas_batch_jobs.configure(scrollregion=self.canvas_batch_jobs.bbox("all")),
        )
        self.canvas_batch_jobs.bind(
            "<Configure>",
            lambda e: self.canvas_batch_jobs.itemconfigure(self._batch_jobs_canvas_win, width=e.width),
        )
        frm_jobs_scroll.bind(
            "<Enter>",
            lambda _e: self.canvas_batch_jobs.bind_all("<MouseWheel>", self._on_batch_mousewheel),
        )
        frm_jobs_scroll.bind(
            "<Leave>",
            lambda _e: self.canvas_batch_jobs.unbind_all("<MouseWheel>"),
        )

        # Controls
        frm_ctrl = ttk.Frame(self.root)
        frm_ctrl.pack(fill="x", **pad)

        ttk.Button(frm_ctrl, text="Save Config", command=self.save_config_file).pack(side="left", padx=3)

        self.btn_run = ttk.Button(frm_ctrl, text="Run", command=self.start_run)
        self.btn_run.pack(side="left", padx=(14, 3))

        self.btn_stop = ttk.Button(frm_ctrl, text="Stop", command=self.stop_run, state="disabled")
        self.btn_stop.pack(side="left", padx=3)

        # Workflow Progress
        frm_sec = ttk.LabelFrame(self.root, text="Workflow Progress")
        frm_sec.pack(fill="x", **pad)

        grid_sec = ttk.Frame(frm_sec)
        grid_sec.pack(fill="x", padx=6, pady=4)

        for idx, sec in enumerate(self.SECTIONS):
            r, c = divmod(idx, 3)
            card = ttk.Frame(grid_sec, relief="groove", borderwidth=1)
            card.grid(row=r, column=c, sticky="nsew", padx=4, pady=3)
            grid_sec.columnconfigure(c, weight=1)

            ttk.Label(card, text=sec, font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=6, pady=(4, 1))
            lbl_st = ttk.Label(card, text="PENDING", foreground="#64748b", font=("Segoe UI", 8, "bold"))
            lbl_st.pack(anchor="w", padx=6, pady=(0, 4))
            self.section_labels[sec] = lbl_st

        self.var_live_check = tk.StringVar(value="Idle — Ready to run workflow.")
        ttk.Label(frm_sec, textvariable=self.var_live_check, foreground="#0f172a", font=("Segoe UI", 9)).pack(
            anchor="w", padx=10, pady=(2, 6)
        )

        # Execution Log
        frm_log = ttk.LabelFrame(self.root, text="Execution Log (Move mouse to top-left corner for emergency abort)")
        frm_log.pack(fill="both", expand=True, **pad)
        self.txt_log = scrolledtext.ScrolledText(frm_log, height=14, state="disabled")
        self.txt_log.pack(fill="both", expand=True, padx=4, pady=4)

    def _schedule_ui_queue_pump(self):
        if not isinstance(self.root, tk.Misc):
            return
        try:
            if self.root.winfo_exists():
                self.root.after(50, self._drain_ui_queue)
        except Exception:
            pass

    def _drain_ui_queue(self):
        q = getattr(self, "_ui_queue", None)
        if q is not None:
            while True:
                try:
                    fn, args = q.get_nowait()
                except queue.Empty:
                    break
                try:
                    fn(*args)
                except Exception:
                    pass
        self._schedule_ui_queue_pump()

    def _dispatch_ui(self, fn, *args):
        ui_tid = getattr(self, "_ui_thread_id", None)
        if not isinstance(self.root, tk.Misc) or ui_tid is None:
            try:
                self.root.after(0, fn, *args)
            except Exception:
                pass
        elif threading.get_ident() == ui_tid:
            try:
                fn(*args)
            except Exception:
                pass
        else:
            q = getattr(self, "_ui_queue", None)
            if q is not None:
                q.put((fn, args))

    def _show_popup(self, kind: str, title: str, message: str):
        def _present():
            parent = None
            if isinstance(self.root, tk.Misc):
                try:
                    if not self.root.winfo_exists():
                        return
                    parent = self.root
                except Exception:
                    return
            kwargs = {"parent": parent} if parent is not None else {}
            if kind == "error":
                messagebox.showerror(title, message, **kwargs)
            else:
                messagebox.showinfo(title, message, **kwargs)

        self._dispatch_ui(_present)

    def _get_own_hwnd(self) -> int | None:
        if isinstance(self.root, tk.Misc) and threading.get_ident() != getattr(self, "_ui_thread_id", threading.get_ident()):
            return getattr(self, "_own_hwnd", None)
        try:
            return int(self.root.winfo_id())
        except Exception:
            return getattr(self, "_own_hwnd", None)

    def log(self, msg: str):
        ts = time.strftime("%H:%M:%S")
        self._dispatch_ui(self._append_log, f"[{ts}] {msg}\n")

    def _append_log(self, line: str):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", line)
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def set_section_status(self, section: str, status: str):
        color_map = {
            "PENDING": "#64748b",
            "ACTIVE": "#0284c7",
            "WAITING": "#d97706",
            "PASSED": "#16a34a",
            "ERROR": "#dc2626",
        }

        def _upd():
            lbl = self.section_labels.get(section)
            if lbl:
                lbl.configure(text=status, foreground=color_map.get(status, "#334155"))

        self._dispatch_ui(_upd)

    def set_live_check(self, text: str):
        self._dispatch_ui(self.var_live_check.set, text)

    def reset_sections(self):
        for sec in self.SECTIONS:
            self.set_section_status(sec, "PENDING")
        self.set_live_check("Idle — Ready to run workflow.")

    def browse_out(self):
        folder = filedialog.askdirectory(initialdir=resolve_existing_browse_dir(self.var_out.get()))
        if folder:
            self.var_out.set(os.path.normpath(folder))

    def browse_app(self):
        path = filedialog.askopenfilename(
            filetypes=[("Executables & Shortcuts", "*.exe;*.lnk"), ("All Files", "*.*")]
        )
        if path:
            self.var_app_path.set(os.path.normpath(path))

    def _update_period_preview(self, *_args):
        try:
            year = int(self.var_period_year.get().strip())
            month = int(self.var_period_month.get().strip())
            ctx = compute_period_context(year, month)
            self.active_period_ctx = dict(ctx)
            self._gui_period_version = getattr(self, "_gui_period_version", 0) + 1
            self.var_period_tag.set(ctx["period_tag"])
            self.var_period_preview.set(
                f"{ctx['period_label']} | {ctx['period_title_tag']} | {ctx['date_from']} -> {ctx['date_to']}"
            )
        except Exception:
            self.var_period_preview.set("Invalid period (Year 1900-2100, Month 01-12)")

    def _on_batch_mousewheel(self, event):
        if not hasattr(self, "canvas_batch_jobs"):
            return
        try:
            if self.canvas_batch_jobs.winfo_exists():
                delta = int(-1 * (event.delta / 120)) if getattr(event, "delta", 0) else 0
                if delta:
                    self.canvas_batch_jobs.yview_scroll(delta, "units")
        except tk.TclError:
            pass

    @staticmethod
    def _format_batch_job_label(idx: int, job: dict) -> str:
        raw_code = str(job.get("company_code") or "").strip()
        code = raw_code.zfill(2) if raw_code.isdigit() else (raw_code or "--")
        company = str(job.get("company_name") or "").strip()
        raw_fn = str(
            job.get("target_filename") or job.get("export_filename") or job.get("id") or f"Job {idx + 1}"
        ).strip()
        stem = os.path.splitext(os.path.basename(raw_fn))[0] or raw_fn
        if company:
            return f"#{idx + 1}  [{code}] {company} — {stem}"
        return f"#{idx + 1}  [{code}] {stem}"

    def _sync_batch_all_var(self):
        if not hasattr(self, "var_batch_all"):
            return
        jobs = [j for j in (getattr(self, "batch_jobs", None) or []) if isinstance(j, dict)]
        all_enabled = bool(jobs) and all(j.get("enabled", True) for j in jobs)
        if bool(self.var_batch_all.get()) != all_enabled:
            prev_sync = getattr(self, "_syncing_batch_vars", False)
            self._syncing_batch_vars = True
            try:
                self.var_batch_all.set(all_enabled)
            finally:
                self._syncing_batch_vars = prev_sync

    def _on_batch_all_toggle(self, *_args):
        if getattr(self, "_syncing_batch_vars", False):
            return
        self._set_all_batch_jobs(bool(self.var_batch_all.get()))

    def _rebuild_batch_job_checkboxes(self):
        if not hasattr(self, "frm_batch_jobs_list"):
            return
        for child in list(self.frm_batch_jobs_list.winfo_children()):
            child.destroy()
        self.batch_job_vars = []
        self.batch_job_checks = []
        self._syncing_batch_vars = True
        try:
            for idx, job in enumerate(self.batch_jobs):
                if not isinstance(job, dict):
                    continue
                var = tk.BooleanVar(master=self.root, value=bool(job.get("enabled", True)))
                chk = ttk.Checkbutton(
                    self.frm_batch_jobs_list,
                    text=self._format_batch_job_label(idx, job),
                    variable=var,
                )
                chk.pack(anchor="w", fill="x", padx=6, pady=1)
                var.trace_add("write", self._on_batch_job_toggle)
                self.batch_job_vars.append(var)
                self.batch_job_checks.append(chk)
            self._sync_batch_all_var()
        finally:
            self._syncing_batch_vars = False
        if hasattr(self, "canvas_batch_jobs"):
            self.frm_batch_jobs_list.update_idletasks()
            self.canvas_batch_jobs.configure(scrollregion=self.canvas_batch_jobs.bbox("all"))
            self.canvas_batch_jobs.yview_moveto(0.0)

    def _sync_batch_jobs_from_vars(self):
        if getattr(self, "_syncing_batch_vars", False):
            return
        vars_list = getattr(self, "batch_job_vars", None) or []
        if not vars_list:
            return
        for job, var in zip(self.batch_jobs, vars_list):
            if isinstance(job, dict):
                job["enabled"] = bool(var.get())

    def _on_batch_job_toggle(self, *_args):
        if getattr(self, "_syncing_batch_vars", False):
            return
        self._sync_batch_jobs_from_vars()
        self._sync_batch_all_var()
        self._update_batch_summary()

    def _set_all_batch_jobs(self, enabled: bool):
        self._syncing_batch_vars = True
        try:
            for job in self.batch_jobs:
                if isinstance(job, dict):
                    job["enabled"] = enabled
            for var in getattr(self, "batch_job_vars", None) or []:
                var.set(enabled)
            if hasattr(self, "var_batch_all") and bool(self.var_batch_all.get()) != enabled:
                self.var_batch_all.set(enabled)
        finally:
            self._syncing_batch_vars = False
        self._update_batch_summary()

    def select_all_batch_jobs(self):
        self._set_all_batch_jobs(True)

    def clear_all_batch_jobs(self):
        self._set_all_batch_jobs(False)

    def _update_batch_summary(self, *_args):
        self._sync_batch_jobs_from_vars()
        jobs = [j for j in (getattr(self, "batch_jobs", None) or []) if isinstance(j, dict)]
        enabled = sum(1 for j in jobs if j.get("enabled", True))
        if not hasattr(self, "var_batch_summary"):
            return
        sel = self.var_batch_selection.get().strip() if hasattr(self, "var_batch_selection") else ""
        if sel and sel.lower() not in ("all", "*"):
            try:
                indices = parse_batch_job_selection(sel, len(jobs))
                sel_enabled = sum(1 for i in indices if jobs[i - 1].get("enabled", True))
                self.var_batch_summary.set(f"Batch: {sel_enabled}/{len(jobs)} selected [{sel}]")
            except ValueError:
                self.var_batch_summary.set("Batch: invalid job selection")
        else:
            self.var_batch_summary.set(f"Batch: {enabled}/{len(jobs)} jobs enabled")

    def load_config_file(self, path: str, default_all_batch_enabled: bool = False):
        with open(path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        self.active_config_path = os.path.abspath(path)
        self.root.title(f"Cash Flow Grabber — {os.path.basename(self.active_config_path)}")
        self.window_regex = cfg.get("window_regex", self.window_regex)
        self.app_path = cfg.get("app_path") or DEFAULT_APP_PATH
        self.launch_if_missing = bool(cfg.get("launch_if_missing", False))
        self.maximize_erp_window = bool(cfg.get("maximize_erp_window", True))
        self.auto_skip_login_and_period = bool(cfg.get("auto_skip_login_and_period", True))
        self.auto_confirm_overwrite = bool(cfg.get("auto_confirm_overwrite", True))
        self.scale_click_xy = bool(cfg.get("scale_click_xy", False))
        self.speed_multiplier = float(cfg.get("speed_multiplier", 1.0))
        self.max_window_wait = float(cfg.get("max_window_wait", 25.0))
        self.max_image_wait = float(cfg.get("max_image_wait", 30.0))
        self.image_confidence = float(cfg.get("image_confidence", 0.85))
        self.export_verify_timeout = float(cfg.get("export_verify_timeout", 15.0))
        self.strict_window_check = bool(cfg.get("strict_window_check", True))
        self.verify_save_file = bool(cfg.get("verify_save_file", True))
        self.export_filename = str(
            cfg.get("export_filename") or cfg.get("target_filename") or DEFAULT_EXPORT_FILENAME
        )
        self.enforce_full_sop_manifest = bool(cfg.get("enforce_full_sop_manifest", False))
        self.sop_expected_exports = list(cfg.get("sop_expected_exports") or SOP_EXPECTED_EXPORTS)

        self.var_out.set(cfg.get("output_folder", self.var_out.get()))
        self.var_app_path.set(self.app_path)
        self.var_launch_missing.set(self.launch_if_missing)

        py, pm = parse_period_from_config(cfg)
        self.var_period_year.set(str(py))
        self.var_period_month.set(f"{pm:02d}")
        self._update_period_preview()

        self.active_company_ctx = compute_company_context(
            str(cfg.get("company_name") or ""),
            str(cfg.get("company_code") or ""),
        )

        self.batch_jobs = copy.deepcopy([j for j in (cfg.get("batch_jobs") or []) if isinstance(j, dict)])
        if default_all_batch_enabled:
            for job in self.batch_jobs:
                job["enabled"] = True
        self.report_templates = dict(cfg.get("report_templates") or {})
        self._rebuild_batch_job_checkboxes()
        self.var_run_batch.set(bool(cfg.get("run_batch_mode", False)))
        self.var_batch_selection.set(str(cfg.get("batch_job_selection") or ""))
        self._update_batch_summary()

        if cfg.get("username"):
            self.var_username.set(str(cfg["username"]))

        self.steps = list(cfg.get("steps", []))
        self.reset_sections()
        mode_str = "Batch" if bool(cfg.get("run_batch_mode", False)) else "Single"
        self.log(
            f"Config: {os.path.basename(self.active_config_path)} ({len(self.steps)} steps, "
            f"{len(self.batch_jobs)} batch jobs, mode={mode_str}) | "
            f"Period: {self.active_period_ctx['period_label']} {self.active_period_ctx['period_title_tag']} | "
            f"Company: {self.active_company_ctx['company_title']}."
        )

    def build_config(self) -> dict:
        if not isinstance(self.steps, list):
            raise ValueError("Steps must be a JSON array [...]")
        self._sync_batch_jobs_from_vars()
        steps = copy.deepcopy(self.steps)
        year = int(self.var_period_year.get().strip())
        month = int(self.var_period_month.get().strip())
        period_ctx = compute_period_context(year, month)
        self.active_period_ctx = dict(period_ctx)
        self.var_period_tag.set(period_ctx["period_tag"])
        ac = getattr(self, "active_company_ctx", None) or {}
        company_ctx = compute_company_context(
            str(ac.get("company_name") or ""),
            str(ac.get("company_code") or ""),
        )
        self.active_company_ctx = dict(company_ctx)
        exp_ctx = compute_export_context(str(getattr(self, "export_filename", "") or ""))
        run_batch = bool(self.var_run_batch.get())
        batch_sel = self.var_batch_selection.get().strip()
        # NOTE: Never persist self.var_password to disk.
        out_cfg = {
            "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "output_folder": self.var_out.get().strip(),
            "window_regex": self.window_regex,
            "run_batch_mode": run_batch,
            "batch_job_selection": batch_sel,
            "export_filename": exp_ctx["export_filename"],
            "company_name": company_ctx["company_name"],
            "company_code": company_ctx["company_code"],
            "company_title": company_ctx["company_title"],
            "period_year": year,
            "period_month": month,
            "period_label": period_ctx["period_label"],
            "period_tag": period_ctx["period_tag"],
            "period_title_tag": period_ctx["period_title_tag"],
            "target_period_tag": period_ctx["target_period_tag"],
            "period_fy_year_option": period_ctx["period_fy_year_option"],
            "period_month_option": period_ctx["period_month_option"],
            "date_from": period_ctx["date_from"],
            "date_to": period_ctx["date_to"],
            "app_path": self.var_app_path.get().strip() or DEFAULT_APP_PATH,
            "launch_if_missing": self.var_launch_missing.get(),
            "maximize_erp_window": self.maximize_erp_window,
            "auto_skip_login_and_period": self.auto_skip_login_and_period,
            "auto_confirm_overwrite": self.auto_confirm_overwrite,
            "scale_click_xy": self.scale_click_xy,
            "enforce_full_sop_manifest": self.enforce_full_sop_manifest,
            "sop_expected_exports": self.sop_expected_exports,
            "speed_multiplier": float(self.speed_multiplier),
            "max_window_wait": float(self.max_window_wait),
            "max_image_wait": float(self.max_image_wait),
            "image_confidence": float(self.image_confidence),
            "export_verify_timeout": float(self.export_verify_timeout),
            "strict_window_check": bool(self.strict_window_check),
            "verify_save_file": bool(self.verify_save_file),
            "steps": steps,
        }
        if self.report_templates:
            out_cfg["report_templates"] = self.report_templates
        if self.batch_jobs:
            out_cfg["batch_jobs"] = copy.deepcopy(self.batch_jobs)
        return out_cfg

    def _persist_config_to_disk(self, cfg: dict, target_path: str | None = None) -> str:
        dest = os.path.abspath(target_path or getattr(self, "active_config_path", None) or DEFAULT_CONFIG)
        if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
            meipass = os.path.abspath(getattr(sys, "_MEIPASS"))
            try:
                if os.path.commonpath([dest, meipass]) == meipass:
                    dest = os.path.join(resolve_base_dir(), "grabber_config.json")
            except ValueError:
                pass
        os.makedirs(os.path.dirname(dest) or BASE_DIR, exist_ok=True)
        with open(dest, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
        return dest

    def save_config_file(self, path: str | None = None):
        try:
            cfg = self.build_config()
            errs = validate_config(cfg)
            if errs:
                messagebox.showwarning("Config Validation Warnings", "\n".join(errs[:10]))
            saved_path = self._persist_config_to_disk(cfg, path)
            enabled_jobs = sum(1 for j in self.batch_jobs if isinstance(j, dict) and j.get("enabled", True))
            self.log(
                f"Saved config to {saved_path} "
                f"(Period: {cfg['period_label']} {cfg['period_title_tag']}, "
                f"Batch: {enabled_jobs}/{len(self.batch_jobs)} jobs enabled)"
            )
        except Exception as e:
            messagebox.showerror("Save Error", str(e))

    def start_run(self):
        if self.worker and self.worker.is_alive():
            return
        self._update_period_preview()
        try:
            cfg = self.build_config()
        except Exception as e:
            err_msg = f"Unable to build configuration:\n{e}"
            self.log(f"Pre-flight ERROR: Unable to build configuration: {e}")
            self.set_live_check("Pre-flight failed — see Execution Log.")
            self._show_popup("error", "Pre-Flight Check Failed", err_msg)
            return

        credentials = {
            "username": self.var_username.get().strip() or os.environ.get("ERP_USERNAME", "").strip(),
            "password": self.var_password.get() or os.environ.get("ERP_PASSWORD", ""),
        }

        win_regex = cfg.get("window_regex", ".*ERP Desktop App.*")
        erp_state = detect_erp_state(
            win_regex,
            target_period_tag=cfg.get("period_tag", ""),
            ignore_hwnd=self._get_own_hwnd(),
        )
        cfg_base_dir = os.path.dirname(getattr(self, "active_config_path", DEFAULT_CONFIG) or DEFAULT_CONFIG) or BASE_DIR
        preflight_errs, resolved_out = run_preflight_checks(
            cfg,
            credentials=credentials,
            erp_state=erp_state,
            require_username=True,
            base_dir=cfg_base_dir,
        )
        if preflight_errs:
            summary = "Pre-flight checks failed:\n- " + "\n- ".join(preflight_errs[:12])
            for err in preflight_errs[:12]:
                self.log(f"Pre-flight ERROR: {err}")
            self.set_live_check("Pre-flight check failed — see Execution Log.")
            self._show_popup("error", "Pre-Flight Check Failed", summary)
            return

        cfg["output_folder"] = resolved_out
        try:
            self._persist_config_to_disk(cfg)
        except OSError as exc:
            self.log(f"Warning: could not persist config before run: {exc}")

        self.log(f"Pre-flight checks passed (Output Folder: {resolved_out}).")
        self.reset_sections()
        self.stop_event.clear()
        self._own_hwnd = self._get_own_hwnd()

        self.btn_run.configure(state="disabled")
        self.btn_stop.configure(state="normal")

        self.worker = threading.Thread(target=self.run_guarded, args=(cfg, credentials), daemon=True)
        self.worker.start()

    def stop_run(self):
        self.stop_event.set()
        self.log("Stop requested...")

    def _handle_pause_during_wait(self, deadline: float) -> float:
        if self.stop_event.is_set():
            raise InterruptedError("Stopped by user.")
        return deadline

    def wait_gates(self):
        if self.stop_event.is_set():
            raise InterruptedError("Stopped by user.")

    def sleep_checked(self, sec: float):
        deadline = time.time() + max(0.0, sec)
        while time.time() < deadline:
            deadline = self._handle_pause_during_wait(deadline)
            time.sleep(0.1)

    def wait_for_window(
        self, expected_win: str, max_wait: float, section: str, step_no=None
    ) -> tuple[int | None, str]:
        exp = (expected_win or "").strip()
        if not exp:
            return (None, "")

        ignore_hwnd = self._get_own_hwnd()
        deadline = time.time() + max_wait
        status_waiting_set = False
        last_hung_title = ""

        while True:
            deadline = self._handle_pause_during_wait(deadline)

            match = find_matching_window(exp, ignore_hwnd=ignore_hwnd)
            if match:
                hwnd, matched_title = match
                if not is_window_responding(hwnd, matched_title):
                    last_hung_title = matched_title
                    if time.time() >= deadline:
                        break
                    if not status_waiting_set:
                        self.set_section_status(section, "WAITING")
                        status_waiting_set = True
                    self.set_live_check(
                        f"[{section}] Step {step_no}: Window is (Not Responding) — waiting for recovery..."
                    )
                    time.sleep(0.25)
                    continue

                last_hung_title = ""
                focused = bring_window_to_front(hwnd)
                if focused or user32.GetForegroundWindow() == hwnd:
                    self.set_section_status(section, "ACTIVE")
                    return (hwnd, matched_title)

            if time.time() >= deadline:
                break

            if not status_waiting_set:
                self.set_section_status(section, "WAITING")
                status_waiting_set = True

            fg = get_foreground_window_title() or "(none)"
            self.set_live_check(f"[{section}] Step {step_no}: waiting for window '{exp}'... Active: {fg[:60]}")
            time.sleep(0.2)

        if self.strict_window_check:
            if last_hung_title:
                raise RuntimeError(
                    f"Step {step_no}: Timed out after {max_wait:.1f}s while window '{exp}' remained "
                    f"(Not Responding): '{last_hung_title}'."
                )
            fg = get_foreground_window_title() or "(none)"
            raise RuntimeError(
                f"Step {step_no}: Timed out after {max_wait:.1f}s waiting for window '{exp}'. "
                f"Current foreground: '{fg}'."
            )

        self.log(f"Warning (Step {step_no}): window '{exp}' not detected/focused within {max_wait:.1f}s; proceeding.")
        self.set_section_status(section, "ACTIVE")
        return (None, "")

    def wait_for_image(
        self,
        image_path: str,
        confidence: float = 0.85,
        max_wait: float = 30.0,
        region: tuple[int, int, int, int] | None = None,
        section: str = "",
        step_no=None,
    ) -> tuple[int, int, float]:
        if cv2 is None:
            raise RuntimeError(
                "opencv-python (cv2) is required for target_image matching. Install with: pip install opencv-python"
            )

        resolved = resolve_asset_path(image_path)
        if not resolved or not os.path.isfile(resolved):
            raise FileNotFoundError(f"Step {step_no}: target_image not found: '{resolved}' (configured: '{image_path}')")

        with Image.open(resolved) as img:
            tpl_rgb = np.array(img.convert("RGB"))
        tpl_bgr = cv2.cvtColor(tpl_rgb, cv2.COLOR_RGB2BGR)
        tpl_h, tpl_w = tpl_bgr.shape[:2]

        if section:
            self.set_section_status(section, "WAITING")

        deadline = time.time() + max_wait
        best_val = 0.0

        while True:
            deadline = self._handle_pause_during_wait(deadline)

            grab_bbox = None
            offset_x, offset_y = 0, 0
            if region is not None:
                left, top, right, bottom = region
                c_left = max(0, int(left))
                c_top = max(0, int(top))
                c_right = int(right)
                c_bottom = int(bottom)
                if (c_right - c_left) >= tpl_w and (c_bottom - c_top) >= tpl_h:
                    grab_bbox = (c_left, c_top, c_right, c_bottom)
                    offset_x, offset_y = c_left, c_top

            shot = ImageGrab.grab(bbox=grab_bbox) if grab_bbox else ImageGrab.grab()
            if shot.width < tpl_w or shot.height < tpl_h:
                shot = ImageGrab.grab()
                offset_x, offset_y = 0, 0

            screen_bgr = cv2.cvtColor(np.array(shot.convert("RGB")), cv2.COLOR_RGB2BGR)
            res = cv2.matchTemplate(screen_bgr, tpl_bgr, cv2.TM_CCOEFF_NORMED)
            _min_val, max_val, _min_loc, max_loc = cv2.minMaxLoc(res)
            score = float(max_val)
            if score > best_val:
                best_val = score

            if score >= confidence:
                cx = offset_x + int(max_loc[0]) + (tpl_w // 2)
                cy = offset_y + int(max_loc[1]) + (tpl_h // 2)
                if section:
                    self.set_section_status(section, "ACTIVE")
                return (cx, cy, score)

            if time.time() >= deadline:
                break

            self.set_live_check(
                f"[{section}] Step {step_no}: waiting for image '{os.path.basename(resolved)}' "
                f"(best={best_val:.2f}, need={confidence:.2f})"
            )
            time.sleep(0.25)

        raise RuntimeError(
            f"Step {step_no}: Timed out after {max_wait:.1f}s waiting for image '{image_path}' "
            f"(best confidence {best_val:.3f} < required {confidence:.2f})."
        )

    def wait_for_export_file(
        self,
        folder: str,
        before_snap: dict[str, tuple[float, int]],
        timeout: float = 15.0,
        step_no=None,
        expected_ext: str = ".xls",
        expected_filename: str = "",
        auto_confirm_overwrite: bool = True,
    ) -> list[str]:
        self.set_section_status("5. Export & Save File", "WAITING")
        deadline = time.time() + timeout
        ext_lower = (expected_ext or ".xls").lower()

        target_name = (expected_filename or "").strip()
        if target_name and ext_lower and not os.path.splitext(target_name)[1]:
            target_name += ext_lower
        target_lower = target_name.lower()

        last_overwrite_try = 0.0
        ignore_hwnd = self._get_own_hwnd()

        while True:
            deadline = self._handle_pause_during_wait(deadline)

            if auto_confirm_overwrite and (time.time() - last_overwrite_try) >= 1.0:
                if confirm_overwrite_dialog_if_present(ignore_hwnd=ignore_hwnd):
                    last_overwrite_try = time.time()
                    self.log(f"[5. Export & Save File] Step {step_no}: confirmed overwrite prompt (Alt+Y).")

            after_snap = snapshot_folder_files(folder)
            candidates: list[tuple[str, int]] = []

            for name, (mtime, size) in after_snap.items():
                if name.startswith("~$"):
                    continue
                if target_lower:
                    if name.lower() != target_lower:
                        continue
                elif ext_lower and not name.lower().endswith(ext_lower):
                    continue
                if size <= 0:
                    continue
                prev = before_snap.get(name)
                if prev is None or mtime > prev[0] or size != prev[1]:
                    candidates.append((name, size))

            ready_files: list[str] = []
            ready_desc: list[str] = []
            for name, size in candidates:
                full_path = os.path.join(folder, name)
                if is_file_ready(full_path, self.stop_event):
                    ready_files.append(name)
                    ready_desc.append(f"{name} ({size:,} bytes)")

            if ready_files:
                self.log(f"Verified saved file(s) in {folder}: {', '.join(ready_desc)}")
                self.set_section_status("5. Export & Save File", "PASSED")
                return ready_files

            if time.time() >= deadline:
                break

            desc = target_name or f"*{ext_lower}"
            self.set_live_check(
                f"[5. Export & Save File] Step {step_no}: waiting for non-zero unlocked '{desc}' in {folder}..."
            )
            time.sleep(0.25)

        desc = target_name or f"*{ext_lower}"
        raise RuntimeError(
            f"Export verification failed at Step {step_no}: no non-zero unlocked '{desc}' file "
            f"detected in '{folder}' within {timeout:.1f}s."
        )

    def _tiny_pause(self, sec: float):
        if self.stop_event.is_set():
            raise InterruptedError("Stopped by user.")
        if sec > 0:
            time.sleep(sec)

    def _auto_correct_committed_dropdown(
        self,
        committed: str,
        target: str,
        hwnd: int | None,
        click_xy: tuple[int, int] | None,
        dropdown_kind: str,
        max_steps: int,
        initial_direction: str,
    ) -> str:
        cur = committed
        direction = initial_direction
        for _ in range(2):
            if not cur or dropdown_option_matches(cur, target):
                return cur
            corr_delta = compute_dropdown_period_delta(cur, target, dropdown_kind)
            if click_xy is not None:
                pyautogui.click(int(click_xy[0]), int(click_xy[1]))
                self._tiny_pause(0.15)
            if corr_delta is not None and corr_delta != 0:
                step_dir = "up" if corr_delta < 0 else "down"
                step_cnt = min(max_steps, abs(corr_delta))
            else:
                direction = "down" if direction == "up" else "up"
                step_dir = direction
                step_cnt = 1
            for _s in range(step_cnt):
                pyautogui.press(step_dir)
                self._tiny_pause(0.025)
            pyautogui.press("enter")
            self._tiny_pause(0.15)
            nxt = read_dropdown_control_text(hwnd, click_xy)
            if nxt == cur and (corr_delta is None or corr_delta == 0):
                direction = "down" if direction == "up" else "up"
            cur = nxt
        return cur

    def select_dropdown_option(
        self,
        target_text: str,
        hwnd: int | None = None,
        click_xy: tuple[int, int] | None = None,
        dropdown_kind: str = "",
        max_steps: int = 30,
        latest_fy_year: int | None = None,
        section: str = "",
        step_no=None,
    ) -> str:
        target = str(target_text or "").strip()
        if not target:
            raise ValueError(f"Step {step_no}: select_dropdown_option received an empty target option.")
        kind = (dropdown_kind or "").strip().lower()
        max_steps = max(1, int(max_steps))

        if click_xy is not None:
            pyautogui.click(int(click_xy[0]), int(click_xy[1]))
            self._tiny_pause(0.15)

        # Tier 1: Direct Win32 ComboBox item enumeration & exact match selection
        for cand_hwnd in find_dropdown_control_hwnds(hwnd, click_xy):
            selected = try_win32_combobox_select(cand_hwnd, target)
            if selected is not None:
                self.log(f"[{section}] Step {step_no}: selected ComboBox option '{selected}'")
                return selected

        # Tier 2: Readback + directional arrow navigation (live-updating or deferred-commit popup)
        current_text = read_dropdown_control_text(hwnd, click_xy)
        if not current_text:
            pyautogui.press("down")
            self._tiny_pause(0.06)
            current_text = read_dropdown_control_text(hwnd, click_xy)

        if current_text:
            if dropdown_option_matches(current_text, target):
                pyautogui.press("enter")
                self._tiny_pause(0.05)
                return current_text

            delta = compute_dropdown_period_delta(current_text, target, kind)
            direction = "up" if (delta is not None and delta < 0) else "down"

            pyautogui.press(direction)
            self._tiny_pause(0.03)
            next_text = read_dropdown_control_text(hwnd, click_xy)

            if next_text and dropdown_option_matches(next_text, target):
                pyautogui.press("enter")
                self._tiny_pause(0.05)
                return next_text

            if next_text and next_text != current_text:
                # Live-updating control: steer toward target using readable text at every step
                if delta is not None:
                    next_delta = compute_dropdown_period_delta(next_text, target, kind)
                    if next_delta is not None and abs(next_delta) > abs(delta):
                        direction = "down" if direction == "up" else "up"
                prev_text = next_text
                flipped = False
                stagnant = 0
                for _ in range(max_steps):
                    pyautogui.press(direction)
                    self._tiny_pause(0.025)
                    after_text = read_dropdown_control_text(hwnd, click_xy)
                    if after_text and dropdown_option_matches(after_text, target):
                        pyautogui.press("enter")
                        self._tiny_pause(0.05)
                        return after_text
                    if after_text == prev_text:
                        stagnant += 1
                        if stagnant >= 2:
                            if flipped:
                                break
                            direction = "down" if direction == "up" else "up"
                            flipped = True
                            stagnant = 0
                    else:
                        stagnant = 0
                        prev_text = after_text
                raise RuntimeError(
                    f"Step {step_no}: Could not find dropdown option matching '{target}' "
                    f"(last observed '{prev_text}')."
                )

            # Deferred-commit popup (text remains unchanged until Enter commits)
            if delta is not None and abs(delta) > 1:
                rem = min(max_steps, abs(delta) - 1)
                for _ in range(rem):
                    pyautogui.press(direction)
                    self._tiny_pause(0.025)

            pyautogui.press("enter")
            self._tiny_pause(0.15)
            committed = read_dropdown_control_text(hwnd, click_xy)
            if committed and not dropdown_option_matches(committed, target):
                committed = self._auto_correct_committed_dropdown(
                    committed, target, hwnd, click_xy, kind, max_steps, direction
                )
            if committed:
                if dropdown_option_matches(committed, target):
                    return committed
                raise RuntimeError(
                    f"Step {step_no}: Committed dropdown option '{committed}' does not match '{target}'."
                )
            return target

        # Tier 3: Positional arrow fallback when control popup exposes no text while open
        parsed = parse_period_tag_string(target)
        if parsed is None or kind not in ("month", "year"):
            raise RuntimeError(
                f"Step {step_no}: Cannot select dropdown option '{target}'; control text is unreadable."
            )
        target_y, target_m = parsed
        init_dir = "down"
        if kind == "month":
            for _ in range(12):
                pyautogui.press("up")
                self._tiny_pause(0.02)
            for _ in range(compute_fy_month_index(target_m)):
                pyautogui.press("down")
                self._tiny_pause(0.025)
            init_dir = "down"
        else:
            down_cnt = min(max_steps, 30)
            for _ in range(down_cnt):
                pyautogui.press("down")
                self._tiny_pause(0.02)
            ref_latest = int(latest_fy_year) if latest_fy_year is not None else compute_default_latest_fy_year()
            up_cnt = min(max_steps, max(0, ref_latest - target_y))
            for _ in range(up_cnt):
                pyautogui.press("up")
                self._tiny_pause(0.025)
            init_dir = "up"

        pyautogui.press("enter")
        self._tiny_pause(0.15)
        committed = read_dropdown_control_text(hwnd, click_xy)
        if committed and not dropdown_option_matches(committed, target):
            committed = self._auto_correct_committed_dropdown(
                committed, target, hwnd, click_xy, kind, max_steps, init_dir
            )
        if committed and not dropdown_option_matches(committed, target):
            raise RuntimeError(
                f"Step {step_no}: Selected '{committed}' instead of '{target}'."
            )
        return committed or target

    def set_date_picker(
        self,
        target_text: str,
        hwnd: int | None = None,
        click_xy: tuple[int, int] | None = None,
        max_steps: int = 30,
        section: str = "",
        step_no=None,
    ) -> str:
        """Set a VB6 MMM-yyyy UpDown/DTPicker control via click, WM_GETTEXT readback, and arrow keys."""
        parsed_target = parse_period_tag_string(target_text)
        if parsed_target is None:
            raise ValueError(f"Step {step_no}: set_date_picker could not parse target period '{target_text}'.")
        target_year, target_month = parsed_target
        max_steps = max(1, int(max_steps))

        if click_xy is not None:
            pyautogui.click(int(click_xy[0]), int(click_xy[1]))
            self._tiny_pause(0.15)

        cur_txt = read_dropdown_control_text(hwnd, click_xy)
        cur_parsed = parse_period_tag_string(cur_txt) if cur_txt else None
        if cur_parsed is not None:
            cur_year, cur_month = cur_parsed
            has_live = True
        else:
            lt = time.localtime()
            cur_year, cur_month = int(lt.tm_year), int(lt.tm_mon)
            has_live = False

        m_dir, m_steps, _yd, _ys = compute_month_year_picker_steps(
            cur_year, cur_month, target_year, target_month
        )

        if m_steps > 0:
            if has_live:
                prev_txt = cur_txt
                prev_dist = m_steps
                first_check = True
                for _ in range(min(max_steps, 12)):
                    pyautogui.press(m_dir)
                    self._tiny_pause(0.04)
                    after_txt = read_dropdown_control_text(hwnd, click_xy)
                    after_parsed = parse_period_tag_string(after_txt) if after_txt else None
                    if first_check:
                        first_check = False
                        if after_parsed is None or after_txt == prev_txt:
                            for _rem in range(max(0, m_steps - 1)):
                                pyautogui.press(m_dir)
                                self._tiny_pause(0.04)
                            has_live = False
                            cur_month = target_month
                            break
                        new_y, new_m = after_parsed
                        new_dist = min((target_month - new_m) % 12, (new_m - target_month) % 12)
                        cur_year, cur_month = new_y, new_m
                        if cur_month == target_month:
                            break
                        if new_dist > prev_dist:
                            m_dir = "down" if m_dir == "up" else "up"
                        prev_dist = new_dist
                        prev_txt = after_txt
                    else:
                        if after_parsed is not None:
                            cur_year, cur_month = after_parsed
                            if cur_month == target_month:
                                break
            else:
                for _ in range(min(max_steps, m_steps)):
                    pyautogui.press(m_dir)
                    self._tiny_pause(0.04)
                cur_month = target_month

        y_diff = target_year - cur_year
        if y_diff != 0:
            pyautogui.press("right")
            self._tiny_pause(0.08)
            y_dir = "up" if y_diff > 0 else "down"
            y_steps = min(max_steps, abs(y_diff))
            if has_live:
                prev_y_txt = read_dropdown_control_text(hwnd, click_xy)
                prev_y_dist = abs(y_diff)
                first_y = True
                for _ in range(min(max_steps, abs(y_diff) + 4)):
                    pyautogui.press(y_dir)
                    self._tiny_pause(0.04)
                    after_txt = read_dropdown_control_text(hwnd, click_xy)
                    after_parsed = parse_period_tag_string(after_txt) if after_txt else None
                    if first_y:
                        first_y = False
                        if after_parsed is None or after_txt == prev_y_txt:
                            for _rem in range(max(0, y_steps - 1)):
                                pyautogui.press(y_dir)
                                self._tiny_pause(0.04)
                            break
                        cur_year = after_parsed[0]
                        if cur_year == target_year:
                            break
                        if abs(target_year - cur_year) > prev_y_dist:
                            y_dir = "down" if y_dir == "up" else "up"
                        prev_y_dist = abs(target_year - cur_year)
                    else:
                        if after_parsed is not None:
                            cur_year = after_parsed[0]
                            if cur_year == target_year:
                                break
            else:
                for _ in range(y_steps):
                    pyautogui.press(y_dir)
                    self._tiny_pause(0.04)

        return f"{calendar.month_abbr[target_month]}-{target_year}"

    def _step_expected_filename(self, st: dict, runtime_vars: dict[str, str]) -> str:
        raw = resolve_step_text(
            str(st.get("expected_filename") or st.get("target_filename") or st.get("text") or "").strip(),
            runtime_vars,
        )
        return sanitize_save_filename(raw, default_ext=st.get("expected_ext", ".xls"))

    @staticmethod
    def _rect_center(rect: tuple[int, int, int, int]) -> tuple[int, int]:
        return (int((rect[0] + rect[2]) // 2), int((rect[1] + rect[3]) // 2))

    def _perform_save_file_as(
        self,
        hwnd: int | None,
        st: dict,
        runtime_vars: dict[str, str],
        out_dir: str,
        section: str,
        step_no,
    ) -> tuple[str, str]:
        """Type the clean target filename directly into Save File As and commit Save."""
        cfg_base = os.path.dirname(getattr(self, "active_config_path", DEFAULT_CONFIG) or DEFAULT_CONFIG) or BASE_DIR
        folder = resolve_output_folder(resolve_step_text(st.get("folder") or out_dir, runtime_vars), base_dir=cfg_base)
        target_fn = self._step_expected_filename(st, runtime_vars)
        save_name_input = os.path.splitext(target_fn)[0]
        save_mode = str(st.get("save_mode") or "replace").strip().lower() or "replace"
        suffix_val = resolve_step_text(str(st.get("filename_suffix") or ""), runtime_vars).replace('"', "").replace("'", "")
        if folder:
            os.makedirs(folder, exist_ok=True)

        self.log(f"[{section}] Step {step_no}: save export '{target_fn}' ({save_mode}) -> {folder}")
        controls = find_save_dialog_controls(hwnd)
        edit_hwnd = controls.get("edit_hwnd")
        edit_rect = controls.get("edit_rect")
        btn_rect = controls.get("save_btn_rect")
        cur_dir = sanitize_save_folder(str(controls.get("current_folder") or ""))

        if edit_hwnd and edit_rect:
            same_folder = bool(folder and cur_dir and os.path.normcase(cur_dir) == os.path.normcase(folder))
            if folder and not same_folder:
                ex, ey = self._rect_center(edit_rect)
                pyautogui.click(ex, ey)
                self.sleep_checked(0.1)
                pyautogui.hotkey("ctrl", "a")
                pyautogui.press("backspace")
                nav_path = folder if folder.endswith(os.sep) else folder + os.sep
                pyperclip.copy(nav_path)
                pyautogui.hotkey("ctrl", "v")
                self.sleep_checked(0.1)
                pyautogui.press("enter")
                self.sleep_checked(0.45)

                refreshed = find_save_dialog_controls(hwnd)
                edit_hwnd = refreshed.get("edit_hwnd") or edit_hwnd
                edit_rect = refreshed.get("edit_rect") or edit_rect
                btn_rect = refreshed.get("save_btn_rect") or btn_rect
                ref_dir = sanitize_save_folder(str(refreshed.get("current_folder") or ""))
                if ref_dir:
                    cur_dir = ref_dir
                same_folder = bool(folder and cur_dir and os.path.normcase(cur_dir) == os.path.normcase(folder))

            ex, ey = self._rect_center(edit_rect)
            pyautogui.click(ex, ey)
            self.sleep_checked(0.1)
            if save_mode == "suffix" and suffix_val:
                pyautogui.press("right")
                pyperclip.copy(suffix_val)
                pyautogui.hotkey("ctrl", "v")
            else:
                entry_text = (
                    os.path.join(folder, save_name_input)
                    if (folder and cur_dir and not same_folder)
                    else save_name_input
                )
                pyautogui.hotkey("ctrl", "a")
                pyautogui.press("backspace")
                pyperclip.copy(entry_text)
                pyautogui.hotkey("ctrl", "v")
                self.sleep_checked(0.12)
                observed = read_control_text_win32(int(edit_hwnd))
                acceptable = {
                    entry_text.lower(),
                    target_fn.lower(),
                    os.path.join(folder, target_fn).lower() if folder else target_fn.lower(),
                }
                if observed and observed.strip().lower() not in acceptable:
                    self.log(
                        f"[{section}] Step {step_no}: File name readback '{observed}' mismatch; typing '{entry_text}' directly."
                    )
                    pyautogui.click(ex, ey)
                    self.sleep_checked(0.08)
                    pyautogui.hotkey("ctrl", "a")
                    pyautogui.press("backspace")
                    pyautogui.write(entry_text, interval=0.02)

            self.sleep_checked(0.15)
            if btn_rect:
                sx, sy = self._rect_center(btn_rect)
                pyautogui.click(sx, sy)
            else:
                pyautogui.press("enter")
        else:
            pyautogui.hotkey("alt", "d")
            self.sleep_checked(0.25)
            pyperclip.copy(folder)
            pyautogui.hotkey("ctrl", "v")
            pyautogui.press("enter")
            self.sleep_checked(0.35)
            pyautogui.hotkey("alt", "n")
            self.sleep_checked(0.15)
            if save_mode == "suffix" and suffix_val:
                pyautogui.press("right")
                pyperclip.copy(suffix_val)
                pyautogui.hotkey("ctrl", "v")
            else:
                pyautogui.hotkey("ctrl", "a")
                pyautogui.press("backspace")
                pyperclip.copy(save_name_input)
                pyautogui.hotkey("ctrl", "v")
            self.sleep_checked(0.15)
            pyautogui.press("enter")

        return (folder or out_dir, target_fn)

    def _read_gui_period_pair(self) -> tuple[str, str] | None:
        if isinstance(self.root, tk.Misc) and threading.get_ident() != getattr(self, "_ui_thread_id", threading.get_ident()):
            ac = getattr(self, "active_period_ctx", None)
            if isinstance(ac, dict) and ac.get("period_year") and ac.get("period_month"):
                return (str(ac["period_year"]), f"{int(ac['period_month']):02d}")
            return None
        try:
            y_var = getattr(self, "var_period_year", None)
            m_var = getattr(self, "var_period_month", None)
            if y_var is None or m_var is None:
                return None
            return (str(y_var.get()).strip(), str(m_var.get()).strip())
        except Exception:
            return None

    def _read_gui_period_tag(self) -> str:
        if isinstance(self.root, tk.Misc) and threading.get_ident() != getattr(self, "_ui_thread_id", threading.get_ident()):
            ac = getattr(self, "active_period_ctx", None)
            return str(ac.get("period_tag") or "").strip() if isinstance(ac, dict) else ""
        try:
            t_var = getattr(self, "var_period_tag", None)
            return str(t_var.get()).strip() if t_var is not None else ""
        except Exception:
            return ""

    @staticmethod
    def _cfg_period_tags_snapshot(cfg: dict) -> tuple[str, ...]:
        return tuple(
            str(cfg.get(k) or "").strip()
            for k in ("period_tag", "target_period_tag", "period_title_tag", "period_month_option", "period_label")
        )

    def _init_period_state(self, cfg: dict) -> dict:
        py, pm = parse_period_from_config(cfg)
        period_ctx = compute_period_context(py, pm)
        sync_config_period_fields(cfg, period_ctx)
        self.active_period_ctx = dict(period_ctx)
        return {
            "ctx": dict(period_ctx),
            "gui_ver": int(getattr(self, "_gui_period_version", 0)),
            "gui_pair": self._read_gui_period_pair(),
            "gui_tag": self._read_gui_period_tag(),
            "cfg_ym": (cfg.get("period_year"), cfg.get("period_month")),
            "cfg_tags": self._cfg_period_tags_snapshot(cfg),
        }

    def _sync_runtime_period(
        self, cfg: dict, runtime_vars: dict[str, str], period_state: dict
    ) -> dict[str, str]:
        new_ctx: dict[str, str] | None = None
        cur_gui_ver = int(getattr(self, "_gui_period_version", 0))
        cur_gui_pair = self._read_gui_period_pair()
        cur_gui_tag = self._read_gui_period_tag()

        if cur_gui_ver != period_state["gui_ver"] or cur_gui_pair != period_state["gui_pair"]:
            if cur_gui_pair is not None:
                try:
                    new_ctx = compute_period_context(int(cur_gui_pair[0]), int(cur_gui_pair[1]))
                except (TypeError, ValueError):
                    new_ctx = None
            if new_ctx is None and isinstance(getattr(self, "active_period_ctx", None), dict):
                ac = self.active_period_ctx
                if ac.get("period_year") and ac.get("period_month"):
                    try:
                        new_ctx = compute_period_context(int(ac["period_year"]), int(ac["period_month"]))
                    except (TypeError, ValueError):
                        new_ctx = None
        elif cur_gui_tag != period_state["gui_tag"]:
            parsed = parse_period_tag_string(cur_gui_tag)
            if parsed is not None:
                new_ctx = compute_period_context(*parsed)

        if new_ctx is None:
            cur_cfg_ym = (cfg.get("period_year"), cfg.get("period_month"))
            cur_cfg_tags = self._cfg_period_tags_snapshot(cfg)
            if cur_cfg_ym != period_state["cfg_ym"]:
                try:
                    if not isinstance(cur_cfg_ym[0], bool) and not isinstance(cur_cfg_ym[1], bool):
                        new_ctx = compute_period_context(int(cur_cfg_ym[0]), int(cur_cfg_ym[1]))
                except (TypeError, ValueError):
                    new_ctx = None
            elif cur_cfg_tags != period_state["cfg_tags"]:
                for old_v, new_v in zip(period_state["cfg_tags"], cur_cfg_tags):
                    if new_v != old_v and new_v:
                        parsed = parse_period_tag_string(new_v)
                        if parsed is not None:
                            new_ctx = compute_period_context(*parsed)
                            break

        if new_ctx is not None:
            old_tag = period_state["ctx"]["period_tag"]
            sync_config_period_fields(cfg, new_ctx)
            period_state["ctx"] = dict(new_ctx)
            if new_ctx["period_tag"] != old_tag:
                self.log(
                    f"Active run period updated dynamically: {new_ctx['period_label']} "
                    f"{new_ctx['period_title_tag']} ({new_ctx['date_from']} -> {new_ctx['date_to']})"
                )

        period_state["gui_ver"] = cur_gui_ver
        period_state["gui_pair"] = cur_gui_pair
        period_state["gui_tag"] = cur_gui_tag
        period_state["cfg_ym"] = (cfg.get("period_year"), cfg.get("period_month"))
        period_state["cfg_tags"] = self._cfg_period_tags_snapshot(cfg)

        active_ctx = dict(period_state["ctx"])
        runtime_vars.update(active_ctx)
        self.active_period_ctx = active_ctx
        return active_ctx

    def _read_gui_company_pair(self) -> tuple[str, str] | None:
        try:
            n_var = getattr(self, "var_company_name", None)
            c_var = getattr(self, "var_company_code", None)
            if n_var is None or c_var is None:
                return None
            return (str(n_var.get()).strip(), str(c_var.get()).strip())
        except Exception:
            return None

    def _init_company_state(self, cfg: dict) -> dict:
        company_ctx = compute_company_context(str(cfg.get("company_name") or ""), str(cfg.get("company_code") or ""))
        sync_config_company_fields(cfg, company_ctx)
        self.active_company_ctx = dict(company_ctx)
        return {
            "ctx": dict(company_ctx),
            "gui_ver": int(getattr(self, "_gui_company_version", 0)),
            "gui_pair": self._read_gui_company_pair(),
            "cfg_pair": (company_ctx["company_name"], company_ctx["company_code"]),
        }

    def _sync_runtime_company(
        self, cfg: dict, runtime_vars: dict[str, str], company_state: dict
    ) -> dict[str, str]:
        new_ctx: dict[str, str] | None = None
        cur_gui_ver = int(getattr(self, "_gui_company_version", 0))
        cur_gui_pair = self._read_gui_company_pair()
        cur_cfg_pair = (str(cfg.get("company_name") or "").strip(), str(cfg.get("company_code") or "").strip())

        if cur_gui_ver != company_state["gui_ver"] or cur_gui_pair != company_state["gui_pair"]:
            if cur_gui_pair is not None:
                new_ctx = compute_company_context(cur_gui_pair[0], cur_gui_pair[1])
            elif isinstance(getattr(self, "active_company_ctx", None), dict):
                ac = self.active_company_ctx
                new_ctx = compute_company_context(ac.get("company_name", ""), ac.get("company_code", ""))
        elif cur_cfg_pair != company_state["cfg_pair"]:
            new_ctx = compute_company_context(cur_cfg_pair[0], cur_cfg_pair[1])

        if new_ctx is not None:
            sync_config_company_fields(cfg, new_ctx)
            company_state["ctx"] = dict(new_ctx)

        company_state["gui_ver"] = cur_gui_ver
        company_state["gui_pair"] = cur_gui_pair
        company_state["cfg_pair"] = (company_state["ctx"]["company_name"], company_state["ctx"]["company_code"])

        active_ctx = dict(company_state["ctx"])
        runtime_vars.update(active_ctx)
        self.active_company_ctx = active_ctx
        return active_ctx

    def _execute_single_step(
        self,
        st: dict,
        cfg: dict,
        runtime_vars: dict[str, str],
        period_state: dict,
        company_state: dict,
        out_dir: str,
        exec_opts: dict,
        exec_state: dict,
    ) -> tuple[bool, bool, list[str]]:
        self.wait_gates()
        period_ctx = self._sync_runtime_period(cfg, runtime_vars, period_state)
        if exec_opts.get("sync_company_from_gui", True):
            self._sync_runtime_company(cfg, runtime_vars, company_state)

        sec = classify_section(st)
        ignore_hwnd = exec_opts.get("ignore_hwnd")
        win_regex = exec_opts.get("win_regex", "")
        auto_skip = bool(exec_opts.get("auto_skip", True))

        if (sec == "2. Set Period" or st.get("skip_if_period_set")) and auto_skip:
            if exec_state["skip_period"]:
                return (True, False, [])
            if not exec_state["checked_post_login_period"]:
                exec_state["checked_post_login_period"] = True
                post_login_state = detect_erp_state(
                    win_regex, target_period_tag=period_ctx["period_tag"], ignore_hwnd=ignore_hwnd
                )
                if post_login_state["period_set"]:
                    self.log(
                        f"Detected active period [{period_ctx['period_tag']}] after login; skipping Set Period."
                    )
                    self.set_section_status("2. Set Period", "PASSED")
                    exec_state["skip_period"] = True
                    return (True, False, [])

        prev_section = exec_state.get("current_section")
        if prev_section and prev_section != sec:
            self.set_section_status(prev_section, "PASSED")
        exec_state["current_section"] = sec
        self.set_section_status(sec, "ACTIVE")

        step_no = st.get("step", "?")
        exec_state["current_step"] = step_no
        act = (st.get("action") or "").lower()
        exp_win = resolve_step_text(st.get("window", ""), runtime_vars)
        target_image = (st.get("target_image") or "").strip()
        step_timeout = st.get("timeout_seconds")
        fallback_keys = _normalize_hotkey(st.get("fallback_hotkey"))

        skip_win = (st.get("skip_if_window_exists") or "").strip()
        if skip_win:
            resolved_skip_win = resolve_step_text(skip_win, runtime_vars)
            if find_matching_window(resolved_skip_win, ignore_hwnd=ignore_hwnd):
                self.log(f"[{sec}] Step {step_no}: skipping because '{resolved_skip_win}' is already open.")
                return (True, False, [])

        win_timeout = max(1.0, float(step_timeout)) if step_timeout is not None else exec_opts["default_win_wait"]
        img_timeout = max(1.0, float(step_timeout)) if step_timeout is not None else exec_opts["default_img_wait"]
        export_timeout = max(1.0, float(step_timeout)) if step_timeout is not None else exec_opts["default_export_wait"]

        label_prefix = f"{exec_opts['batch_label']} " if exec_opts.get("batch_label") else ""
        self.set_live_check(f"{label_prefix}[{sec}] Step {step_no}: {act} | Target window: {exp_win or '(any)'}")

        # Signal-first: wait for expected window, ensure it is responding, and focus it
        hwnd, _matched_title = self.wait_for_window(exp_win, win_timeout, sec, step_no=step_no)

        raw_delay = float(st.get("delay_before", 0.2)) * exec_opts["mult"]
        if target_image:
            settle = min(raw_delay, 0.3)
            if settle > 0:
                self.sleep_checked(settle)
        elif raw_delay > 0:
            self.sleep_checked(raw_delay)

        verify_this_step = is_export_verify_step(st, cfg)
        pre_snap = snapshot_folder_files(out_dir) if verify_this_step else {}
        used_fallback = False

        verify_target_dir = out_dir
        verify_target_fn = ""
        if act == "click":
            btn = (st.get("button") or "left").lower()
            clicks = int(st.get("clicks", 1) or 1)
            if target_image:
                conf = float(st.get("confidence", exec_opts["default_conf"]))
                region = get_window_rect(hwnd) if hwnd else None
                try:
                    cx, cy, score = self.wait_for_image(
                        target_image,
                        confidence=conf,
                        max_wait=img_timeout,
                        region=region,
                        section=sec,
                        step_no=step_no,
                    )
                    self.log(
                        f"[{sec}] Step {step_no}: {btn} click '{target_image}' @ ({cx}, {cy}) [conf={score:.3f}]"
                    )
                    pyautogui.click(cx, cy, clicks=clicks, button=btn)
                except RuntimeError as img_err:
                    if fallback_keys:
                        self.log(
                            f"[{sec}] Step {step_no}: image wait timed out ({img_err}); "
                            f"sending fallback hotkey {'+'.join(fallback_keys)}."
                        )
                        if hwnd:
                            bring_window_to_front(hwnd)
                        pyautogui.hotkey(*fallback_keys)
                        used_fallback = True
                    else:
                        raise
            else:
                x, y = resolve_click_coords(st, hwnd, scale_click_xy=exec_opts["scale_xy"])
                self.log(f"[{sec}] Step {step_no}: {btn} click ({x}, {y})")
                pyautogui.click(x, y, clicks=clicks, button=btn)

        elif act == "type_text":
            raw_txt = str(st.get("text") or "")
            txt = resolve_step_text(raw_txt, runtime_vars)
            if ("{{username}}" in raw_txt or "{{password}}" in raw_txt) and not txt:
                raise RuntimeError(
                    f"Step {step_no}: Missing runtime credentials. Enter Username/Password in GUI or set ERP_USERNAME / ERP_PASSWORD."
                )
            shown = "********" if is_secret_step(st) else txt
            input_mode = (st.get("input_mode") or "clipboard").strip().lower()
            self.log(f"[{sec}] Step {step_no}: type '{shown}' ({input_mode})")
            if st.get("clear_first"):
                pyautogui.hotkey("ctrl", "a")
                self.sleep_checked(0.05)
            if input_mode == "keyboard":
                interval = max(0.0, float(st.get("type_interval", 0.04)))
                pyautogui.write(txt, interval=interval)
            else:
                pyperclip.copy(txt)
                pyautogui.hotkey("ctrl", "v")

        elif act == "key":
            k = (st.get("key") or "").lower()
            self.log(f"[{sec}] Step {step_no}: key <{k}>")
            if k:
                pyautogui.press(k)

        elif act == "hotkey":
            keys = _normalize_hotkey(st.get("keys") if st.get("keys") is not None else st.get("key"))
            if not keys:
                raise ValueError(f"Step {step_no}: hotkey action has no keys configured.")
            self.log(f"[{sec}] Step {step_no}: hotkey <{'+'.join(keys)}>")
            pyautogui.hotkey(*keys)

        elif act == "set_save_folder":
            folder = resolve_step_text(st.get("folder") or out_dir, runtime_vars)
            self.log(f"[{sec}] Step {step_no}: set save folder -> {folder}")
            pyautogui.hotkey("alt", "d")
            self.sleep_checked(0.25)
            pyperclip.copy(folder)
            pyautogui.hotkey("ctrl", "v")
            pyautogui.press("enter")
            self.sleep_checked(0.4)

        elif act == "save_export_file":
            verify_target_dir, verify_target_fn = self._perform_save_file_as(
                hwnd, st, runtime_vars, out_dir, sec, step_no
            )

        elif act == "select_dropdown_option":
            raw_target = str(st.get("text") or st.get("target_option") or "")
            target_opt = resolve_step_text(raw_target, runtime_vars)
            kind = (st.get("dropdown_kind") or "").strip().lower()
            max_opt_steps = int(st.get("max_steps", 30) or 30)
            latest_fy = st.get("latest_fy_year")
            click_xy = (
                resolve_click_coords(st, hwnd, scale_click_xy=exec_opts["scale_xy"])
                if (_is_number(st.get("x")) and _is_number(st.get("y")))
                else None
            )
            self.log(f"[{sec}] Step {step_no}: select dropdown option '{target_opt}' ({kind or 'generic'})")
            matched_opt = self.select_dropdown_option(
                target_opt,
                hwnd=hwnd,
                click_xy=click_xy,
                dropdown_kind=kind,
                max_steps=max_opt_steps,
                latest_fy_year=int(latest_fy) if latest_fy is not None else None,
                section=sec,
                step_no=step_no,
            )
            self.log(f"[{sec}] Step {step_no}: matched dropdown option '{matched_opt}'")

        elif act == "set_date_picker":
            raw_target = str(st.get("text") or st.get("target_date") or "")
            target_date = resolve_step_text(raw_target, runtime_vars)
            max_opt_steps = int(st.get("max_steps", 30) or 30)
            click_xy = (
                resolve_click_coords(st, hwnd, scale_click_xy=exec_opts["scale_xy"])
                if (_is_number(st.get("x")) and _is_number(st.get("y")))
                else None
            )
            self.log(f"[{sec}] Step {step_no}: set date picker -> '{target_date}'")
            applied_date = self.set_date_picker(
                target_date,
                hwnd=hwnd,
                click_xy=click_xy,
                max_steps=max_opt_steps,
                section=sec,
                step_no=step_no,
            )
            self.log(f"[{sec}] Step {step_no}: date picker set to '{applied_date}'")

        else:
            raise ValueError(f"Unknown action '{act}' at Step {step_no}.")

        if st.get("expect_title_contains"):
            period_ctx = self._sync_runtime_period(cfg, runtime_vars, period_state)
            if exec_opts.get("sync_company_from_gui", True):
                self._sync_runtime_company(cfg, runtime_vars, company_state)
            expected_sub = resolve_step_text(str(st["expect_title_contains"]), runtime_vars)
            self.log(f"[{sec}] Step {step_no}: verifying window title contains '{expected_sub}'")
            if fallback_keys and not used_fallback:
                prev_strict = self.strict_window_check
                self.strict_window_check = True
                try:
                    self.wait_for_window(expected_sub, min(4.0, win_timeout), sec, step_no=step_no)
                except RuntimeError:
                    self.log(
                        f"[{sec}] Step {step_no}: '{expected_sub}' did not appear after click; "
                        f"sending fallback hotkey {'+'.join(fallback_keys)}."
                    )
                    if hwnd:
                        bring_window_to_front(hwnd)
                    pyautogui.hotkey(*fallback_keys)
                    self.strict_window_check = prev_strict
                    self.wait_for_window(expected_sub, win_timeout, sec, step_no=step_no)
                finally:
                    self.strict_window_check = prev_strict
            else:
                self.wait_for_window(expected_sub, win_timeout, sec, step_no=step_no)

        saved: list[str] = []
        if verify_this_step:
            expected_ext = st.get("expected_ext", ".xls")
            expected_fn = sanitize_save_filename(
                verify_target_fn
                or resolve_step_text(
                    str(st.get("expected_filename") or st.get("target_filename") or ""), runtime_vars
                ),
                default_ext=expected_ext,
            )
            saved = self.wait_for_export_file(
                verify_target_dir or out_dir,
                pre_snap,
                timeout=export_timeout,
                step_no=step_no,
                expected_ext=expected_ext,
                expected_filename=expected_fn,
                auto_confirm_overwrite=exec_opts["auto_overwrite"],
            )

        return (False, verify_this_step, saved)

    def run_guarded(self, cfg: dict, credentials: dict | None = None):
        exec_state: dict = {
            "current_section": None,
            "current_step": None,
            "current_job": "",
            "skip_period": False,
            "checked_post_login_period": False,
        }
        popup_request: tuple[str, str, str] | None = None
        try:
            if not isinstance(cfg, dict):
                raise ValueError("Configuration must be a JSON object.")

            win_regex = cfg.get("window_regex", ".*ERP Desktop App.*")
            ignore_hwnd = self._get_own_hwnd()
            period_state = self._init_period_state(cfg)
            company_state = self._init_company_state(cfg)
            creds = credentials or {}
            period_ctx = compute_period_context(
                int(period_state["ctx"]["period_year"]),
                int(period_state["ctx"]["period_month"]),
            )
            erp_state = detect_erp_state(win_regex, target_period_tag=period_ctx["period_tag"], ignore_hwnd=ignore_hwnd)

            cfg_base_dir = os.path.dirname(getattr(self, "active_config_path", DEFAULT_CONFIG) or DEFAULT_CONFIG) or BASE_DIR
            preflight_errs, resolved_out = run_preflight_checks(
                cfg,
                credentials=credentials,
                erp_state=erp_state,
                require_username=False,
                base_dir=cfg_base_dir,
            )
            if preflight_errs:
                raise ValueError("Pre-flight checks failed:\n- " + "\n- ".join(preflight_errs[:10]))

            mult = max(0.1, float(cfg.get("speed_multiplier", 1.0)))
            default_win_wait = max(1.0, float(cfg.get("max_window_wait", 25.0)))
            default_img_wait = max(1.0, float(cfg.get("max_image_wait", 30.0)))
            default_conf = float(cfg.get("image_confidence", 0.85))
            default_export_wait = max(1.0, float(cfg.get("export_verify_timeout", 15.0)))
            self.strict_window_check = bool(cfg.get("strict_window_check", self.strict_window_check))
            scale_xy = bool(cfg.get("scale_click_xy", True))
            auto_skip = bool(cfg.get("auto_skip_login_and_period", True))
            auto_overwrite = bool(cfg.get("auto_confirm_overwrite", True))
            run_batch_mode = bool(cfg.get("run_batch_mode", False))
            out_dir = resolved_out
            steps = cfg.get("steps", [])

            runtime_vars = {
                "username": str(creds.get("username") or os.environ.get("ERP_USERNAME", "")).strip() or DEFAULT_USERNAME,
                "password": str(creds.get("password") or os.environ.get("ERP_PASSWORD", "")),
                "output_folder": out_dir,
                "filename_suffix": "",
                **compute_export_context(str(cfg.get("export_filename") or cfg.get("target_filename") or "")),
            }
            period_ctx = self._sync_runtime_period(cfg, runtime_vars, period_state)
            self._sync_runtime_company(cfg, runtime_vars, company_state)
            target_period_tag = period_ctx["period_tag"]
            self.log(
                f"Run period locked: {period_ctx['period_label']} [{target_period_tag}] "
                f"({period_ctx['date_from']} -> {period_ctx['date_to']})"
            )
            dpi_info = get_display_dpi_info()
            self.log(
                f"Display DPI: {dpi_info['scale_pct']}% ({dpi_info['dpi']} DPI, awareness={dpi_info['dpi_awareness']})"
            )

            if not erp_state["running"] and cfg.get("launch_if_missing") and cfg.get("app_path"):
                exec_state["current_section"] = "1. Login & Auth"
                exec_state["current_step"] = "launch"
                app_path = str(cfg["app_path"]).strip()
                if not os.path.exists(app_path):
                    raise RuntimeError(f"Configured 'app_path' does not exist: '{app_path}'")
                self.log(f"ERP Desktop App not detected; launching '{app_path}'...")
                os.startfile(app_path)
                self.wait_for_window("ERP Desktop App", default_win_wait, "1. Login & Auth", step_no="launch")
                period_ctx = self._sync_runtime_period(cfg, runtime_vars, period_state)
                erp_state = detect_erp_state(
                    win_regex, target_period_tag=period_ctx["period_tag"], ignore_hwnd=ignore_hwnd
                )

            if erp_state["running"] and erp_state["hwnd"]:
                if cfg.get("maximize_erp_window", True):
                    maximize_window(erp_state["hwnd"])
                bring_window_to_front(erp_state["hwnd"])
            elif win_regex:
                focus_window_by_regex(win_regex)

            initial_logged_in = bool(erp_state["logged_in"])
            exec_state["checked_post_login_period"] = initial_logged_in
            skip_login = auto_skip and initial_logged_in
            skip_period = auto_skip and erp_state["period_set"]
            exec_state["skip_period"] = skip_period
            if skip_login:
                self.log(f"Detected already logged-in ERP Desktop App ('{erp_state['title']}'); skipping Login.")
                self.set_section_status("1. Login & Auth", "PASSED")
            if skip_period:
                self.log(f"Detected active period [{period_ctx['period_tag']}]; skipping Set Period.")
                self.set_section_status("2. Set Period", "PASSED")

            run_start_snap = snapshot_folder_files(out_dir)
            verified_exports = 0
            verified_files: set[str] = set()
            verified_files_ordered: list[str] = []
            seen_verified_lower: set[str] = set()

            def _record_saved(saved_list: list[str]):
                for fname in saved_list:
                    verified_files.add(fname)
                    low = fname.lower()
                    if low not in seen_verified_lower:
                        seen_verified_lower.add(low)
                        verified_files_ordered.append(fname)

            expected_exports = 0
            expected_job_count: int | None = None
            expected_job_files_ordered: list[str] = []

            exec_opts = {
                "mult": mult,
                "default_win_wait": default_win_wait,
                "default_img_wait": default_img_wait,
                "default_conf": default_conf,
                "default_export_wait": default_export_wait,
                "scale_xy": scale_xy,
                "auto_skip": auto_skip,
                "auto_overwrite": auto_overwrite,
                "ignore_hwnd": ignore_hwnd,
                "win_regex": win_regex,
                "sync_company_from_gui": True,
                "batch_label": "",
            }

            if run_batch_mode:
                all_jobs = [j for j in (cfg.get("batch_jobs") or []) if isinstance(j, dict)]
                sel_spec = str(cfg.get("batch_job_selection") or "").strip()
                selected_indices = parse_batch_job_selection(sel_spec, len(all_jobs))
                selected_jobs = [
                    (pos, all_jobs[pos - 1])
                    for pos in selected_indices
                    if all_jobs[pos - 1].get("enabled", True)
                ]
                if not selected_jobs:
                    raise ValueError("No enabled batch jobs match the configured batch job selection.")

                expected_job_count = len(selected_jobs)
                expected_job_files_ordered = [
                    fname
                    for fname in (
                        compute_batch_job_context(job, index=job_num)["target_filename"]
                        for job_num, job in selected_jobs
                    )
                    if fname
                ]

                setup_steps: list[dict] = []
                for st in steps:
                    if not st.get("enabled", True):
                        continue
                    sec = classify_section(st)
                    if sec not in ("1. Login & Auth", "2. Set Period"):
                        continue
                    if skip_login and (sec == "1. Login & Auth" or st.get("skip_if_logged_in")):
                        continue
                    if skip_period and (sec == "2. Set Period" or st.get("skip_if_period_set")):
                        continue
                    setup_steps.append(st)

                expected_exports = sum(1 for st in setup_steps if is_export_verify_step(st, cfg))
                for job_num, job in selected_jobs:
                    j_ctx = compute_batch_job_context(job, index=job_num)
                    j_preview_steps = expand_batch_job_steps(job, cfg, skip_set_company=True)
                    job_export_cnt = sum(1 for js in j_preview_steps if is_export_verify_step(js, cfg))
                    if cfg.get("verify_save_file", True) and job_export_cnt == 0:
                        raise ValueError(
                            f"Batch job '{j_ctx['job_id']}' ({j_ctx['target_filename']}) has no verified export step."
                        )
                    expected_exports += job_export_cnt

                sel_note = f" subset=[{sel_spec}]" if sel_spec else ""
                self.log(
                    f"Batch Mode enabled{sel_note}: executing shared setup + {len(selected_jobs)} job(s) "
                    f"({expected_exports} verified export(s) expected)."
                )
                for st in setup_steps:
                    _sk, _vf, saved = self._execute_single_step(
                        st, cfg, runtime_vars, period_state, company_state, out_dir, exec_opts, exec_state
                    )
                    if saved:
                        verified_exports += 1
                        _record_saved(saved)

                last_company_key: tuple[str, str] | None = None
                exec_opts["sync_company_from_gui"] = False
                for run_pos, (job_num, job) in enumerate(selected_jobs, 1):
                    j_ctx = compute_batch_job_context(job, index=job_num)
                    comp_ctx = compute_company_context(j_ctx["company_name"], j_ctx["company_code"])
                    sync_config_company_fields(cfg, comp_ctx)
                    company_state["ctx"] = dict(comp_ctx)
                    company_state["cfg_pair"] = (comp_ctx["company_name"], comp_ctx["company_code"])
                    runtime_vars.update(j_ctx)
                    self.active_company_ctx = dict(comp_ctx)
                    exec_state["current_job"] = f"Job #{job_num} ({j_ctx['target_filename']})"

                    comp_key = (comp_ctx["company_name"].lower(), comp_ctx["company_title"].lower())
                    skip_set_co = bool(job.get("skip_set_company"))
                    if not skip_set_co and job.get("skip_set_company_if_active", True):
                        if last_company_key is not None and comp_key == last_company_key:
                            skip_set_co = True
                        elif comp_ctx["company_title"] != "ERP Desktop App" and find_matching_window(
                            comp_ctx["company_title"], ignore_hwnd=ignore_hwnd
                        ):
                            skip_set_co = True

                    j_steps = expand_batch_job_steps(job, cfg, skip_set_company=skip_set_co)
                    exec_opts["batch_label"] = f"[Batch {run_pos}/{len(selected_jobs)} (#{job_num})]"
                    self.log(
                        f"[Batch {run_pos}/{len(selected_jobs)}] #{job_num} {j_ctx['job_id']}: {j_ctx['company_title']} | "
                        f"{j_ctx['report_type']} -> {j_ctx['target_filename']}"
                        + (" (Set Company skipped: already active)" if skip_set_co else "")
                    )
                    for js in j_steps:
                        _sk, _vf, saved = self._execute_single_step(
                            js, cfg, runtime_vars, period_state, company_state, out_dir, exec_opts, exec_state
                        )
                        if saved:
                            verified_exports += 1
                            _record_saved(saved)
                    last_company_key = comp_key
                exec_state["current_job"] = ""
            else:
                active_steps: list[dict] = []
                for st in steps:
                    if not st.get("enabled", True):
                        continue
                    sec = classify_section(st)
                    if skip_login and (sec == "1. Login & Auth" or st.get("skip_if_logged_in")):
                        continue
                    if skip_period and (sec == "2. Set Period" or st.get("skip_if_period_set")):
                        continue
                    active_steps.append(st)

                expected_exports = sum(1 for st in active_steps if is_export_verify_step(st, cfg))
                single_target = str(runtime_vars.get("export_filename") or "").strip()
                if single_target:
                    expected_job_files_ordered = [single_target]
                for st in active_steps:
                    _sk, _vf, saved = self._execute_single_step(
                        st, cfg, runtime_vars, period_state, company_state, out_dir, exec_opts, exec_state
                    )
                    if saved:
                        verified_exports += 1
                        _record_saved(saved)

            if exec_state.get("current_section"):
                self.set_section_status(exec_state["current_section"], "PASSED")

            manifest = [str(x).strip() for x in cfg.get("sop_expected_exports", []) if str(x).strip()]
            if cfg.get("enforce_full_sop_manifest") and manifest:
                ok, missing = verify_export_completeness(out_dir, manifest, run_start_snap, verified_files)
                if not ok:
                    raise RuntimeError(
                        "Export completeness check failed; missing/stale SOP files: " + ", ".join(missing)
                    )
                self.log(f"Verified complete SOP export manifest ({len(manifest)}/{len(manifest)} files).")

            exported_entries = collect_run_exported_files(
                out_dir,
                run_start_snap,
                verified_files_ordered,
                expected_files_ordered=expected_job_files_ordered,
            )
            total_export_bytes = sum(sz for _, sz in exported_entries)
            final_period_ctx = dict(period_state.get("ctx") or period_ctx)
            self.set_live_check(
                f"Completed all enabled steps cleanly ({len(exported_entries)} exported file(s))."
            )
            self.log("Guarded workflow completed successfully.")
            if exported_entries:
                self.log(
                    f"Export Summary: {len(exported_entries)} file(s) "
                    f"({format_file_size(total_export_bytes)} total) in {out_dir}:"
                )
                for idx, (fname, fsize) in enumerate(exported_entries, 1):
                    self.log(f"  {idx}. {fname} ({format_file_size(fsize)})")
            else:
                self.log(f"Export Summary: 0 new/updated .xls files detected in {out_dir}.")
            completion_msg = format_completion_popup_message(
                final_period_ctx,
                out_dir,
                exported_entries,
                run_batch_mode=run_batch_mode,
                expected_job_count=expected_job_count,
            )
            popup_request = ("info", "Cash Flow Grabber — Run Completed", completion_msg)

        except InterruptedError as ie:
            cur_sec = exec_state.get("current_section")
            if cur_sec:
                self.set_section_status(cur_sec, "PENDING")
            self.set_live_check(f"Stopped: {ie}")
            self.log(str(ie))
            popup_request = None

        except Exception as e:
            cur_sec = exec_state.get("current_section")
            cur_step = exec_state.get("current_step")
            cur_job = exec_state.get("current_job", "")
            if cur_sec:
                self.set_section_status(cur_sec, "ERROR")
            err_msg = f"[{cur_sec or 'Workflow'}] {e}"
            self.set_live_check(f"ERROR: {err_msg}")
            self.log(f"ERROR: {err_msg}")
            popup_err_msg = format_error_popup_message(cur_sec, cur_step, e, job_label=cur_job)
            popup_request = ("error", "Cash Flow Grabber — Run Failed", popup_err_msg)

        finally:
            self._dispatch_ui(self._reset_controls)
            if popup_request is not None:
                self._show_popup(*popup_request)

    def _reset_controls(self):
        self.btn_run.configure(state="normal")
        self.btn_stop.configure(state="disabled")


if __name__ == "__main__":
    enable_dpi_awareness()
    root = tk.Tk()
    app = GrabberMonitorGUI(root)
    root.mainloop()
