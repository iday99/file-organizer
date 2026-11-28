# -*- coding: utf-8 -*-
"""批量整理文件：多来源、多方案、可过滤、可预览、可撤销的文件归档工具。"""

import os
import re
import csv
import sys
import json
import stat
import queue
import shutil
import hashlib
import threading
import subprocess
import webbrowser
import tkinter as tk
from datetime import datetime
from tkinter import ttk, filedialog, messagebox, simpledialog

APP_TITLE = "文件整理工具"
APP_VERSION = 2
RELEASE_DATE = "2026-11-28"
COPYRIGHT = "© 2026 aiwenming.com"
MODES = ["自动加序号（推荐）", "跳过同名", "覆盖同名"]
ORGANIZE_MODES = [
    "扁平存放", "保留相对目录",
    "按后缀分类", "按类型大类", "按年归档", "按年月归档", "按年月日归档",
    "按创建年月", "按来源目录", "按大小区间", "按文件名首字符", "自定义模板",
]
TYPE_CATEGORIES = {
    "文档": {"txt", "md", "doc", "docx", "pdf", "xls", "xlsx", "ppt", "pptx", "csv", "rtf", "odt", "epub"},
    "图片": {"jpg", "jpeg", "png", "gif", "bmp", "webp", "heic", "svg", "tif", "tiff", "ico", "psd"},
    "视频": {"mp4", "mov", "avi", "mkv", "wmv", "flv", "webm", "m4v", "mpg", "mpeg"},
    "音频": {"mp3", "wav", "flac", "aac", "m4a", "ogg", "wma", "ape"},
    "压缩包": {"zip", "rar", "7z", "tar", "gz", "bz2", "xz"},
    "程序与代码": {"exe", "msi", "bat", "py", "js", "ts", "html", "css", "json", "xml", "sh", "java", "cpp", "c", "go", "rs"},
}
DEFAULT_TEMPLATE = "{type}/{yearmonth}"
DEFAULT_EXT = ".txt, .md, .pdf, .docx, .xlsx, .jpg, .png, .mp4"
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
HISTORY_PATH = os.path.join(BASE_DIR, "history.json")
WEBSITE_URL = "https://www.aiwenming.com/"
DONATE_QR_PATH = os.path.join(BASE_DIR, "打赏.png")

PRESETS = [
    ".txt, .md, .doc, .docx, .pdf, .xls, .xlsx, .ppt, .pptx",
    ".jpg, .jpeg, .png, .gif, .bmp, .webp, .heic, .svg",
    ".mp4, .mov, .avi, .mkv, .wmv, .flv, .webm",
    ".mp3, .wav, .flac, .aac, .m4a, .ogg",
    ".zip, .rar, .7z, .tar, .gz",
]

SIZE_UNITS = {"B": 1, "KB": 1024, "MB": 1024 ** 2, "GB": 1024 ** 3}
DEFAULT_PROFILE = {
    "src_dirs": [],
    "out": "",
    "ext": DEFAULT_EXT,
    "min_size": "",
    "max_size": "",
    "size_unit": "KB",
    "recursive": True,
    "mode": MODES[0],
    "exclude_dirs": ".git, node_modules, __pycache__",
    "name_filter": "",
    "use_regex": False,
    "mtime_from": "",
    "mtime_to": "",
    "include_hidden": False,
    "include_empty": True,
    "organize": ORGANIZE_MODES[0],
    "organize_template": DEFAULT_TEMPLATE,
    "copy_mode": False,
    "dedupe": False,
}
THEMES = {
    "light": {
        "bg": "#f5f7fb", "card": "#ffffff", "card_alt": "#fafbfe",
        "fg": "#202a3c", "muted": "#6c778c", "hint": "#9aa5b8",
        "border": "#e9edf4", "heading": "#f4f6fa", "odd": "#fcfdff",
        "accent": "#4f6ef7", "accent_active": "#3f58d9", "accent_disabled": "#c3cdf2",
        "accent_text": "#ffffff", "accent_surface": "#f1f4ff",
        "entry": "#ffffff", "log": "#4b5670", "select": "#e5ebff",
    },
    "dark": {
        "bg": "#121722", "card": "#1b2230", "card_alt": "#1f2735",
        "fg": "#e9eef9", "muted": "#9aa7bd", "hint": "#78859c",
        "border": "#28313f", "heading": "#202837", "odd": "#1d2431",
        "accent": "#8194ff", "accent_active": "#9dabff", "accent_disabled": "#4a5570",
        "accent_text": "#101628", "accent_surface": "#27325a",
        "entry": "#242d3d", "log": "#bcc7d9", "select": "#35456f",
    },
}

try:
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass


def parse_extensions(text):
    exts = set()
    for token in re.split(r"[,，;；\s]+", (text or "").strip()):
        token = token.strip().lstrip(".").lower()
        if token:
            exts.add(token)
    return sorted(exts)


def parse_tokens(text):
    return sorted({t.strip().lower() for t in re.split(r"[,，;；\s]+", (text or "").strip()) if t.strip()})


SIZE_UNITS = {"B": 1, "KB": 1024, "MB": 1024 ** 2, "GB": 1024 ** 3}


def parse_size(text, unit):
    text = (text or "").strip()
    if not text:
        return None
    try:
        value = float(text)
    except ValueError:
        raise ValueError(f"文件大小必须是数字：{text}")
    if value < 0:
        raise ValueError("文件大小不能为负数。")
    return int(value * SIZE_UNITS[unit])


def parse_date(text, end=False):
    text = (text or "").strip()
    if not text:
        return None
    try:
        value = datetime.strptime(text, "%Y-%m-%d")
    except ValueError:
        raise ValueError(f"日期格式应为 YYYY-MM-DD：{text}")
    if end:
        value = value.replace(hour=23, minute=59, second=59)
    return value.timestamp()


def norm(path):
    return os.path.normcase(os.path.abspath(path))


def is_subpath(child, parent):
    try:
        return os.path.commonpath([norm(child), norm(parent)]) == norm(parent)
    except ValueError:
        return False


def human_size(num):
    num = float(num or 0)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if num < 1024 or unit == "TB":
            return f"{num:.0f} {unit}" if unit == "B" else f"{num:.1f} {unit}"
        num /= 1024


def file_hash(path):
    digest = hashlib.blake2b(digest_size=16)
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def is_hidden(path, name):
    if name.startswith("."):
        return True
    try:
        attrs = os.stat(path).st_file_attributes
        return bool(attrs & getattr(stat, "FILE_ATTRIBUTE_HIDDEN", 0))
    except Exception:
        return False


def read_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else default
    except (OSError, ValueError):
        return default


def write_json(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except OSError:
        return False


def clean_profile(data):
    profile = dict(DEFAULT_PROFILE)
    if isinstance(data, dict):
        for key in DEFAULT_PROFILE:
            if key in data:
                profile[key] = data[key]
    for key in ("out", "ext", "min_size", "max_size", "size_unit", "mode",
                "exclude_dirs", "name_filter", "mtime_from", "mtime_to", "organize",
                "organize_template"):
        if not isinstance(profile[key], str):
            profile[key] = DEFAULT_PROFILE[key]
    if not isinstance(profile["src_dirs"], list):
        profile["src_dirs"] = []
    profile["src_dirs"] = [p for p in profile["src_dirs"] if isinstance(p, str) and p.strip()]
    for key in ("recursive", "use_regex", "include_hidden", "include_empty", "copy_mode", "dedupe"):
        if not isinstance(profile[key], bool):
            profile[key] = DEFAULT_PROFILE[key]
    if profile["size_unit"] not in SIZE_UNITS:
        profile["size_unit"] = DEFAULT_PROFILE["size_unit"]
    if profile["mode"] not in MODES:
        profile["mode"] = DEFAULT_PROFILE["mode"]
    if profile["organize"] not in ORGANIZE_MODES:
        profile["organize"] = DEFAULT_PROFILE["organize"]
    return profile


def load_config(path=None):
    path = path or CONFIG_PATH
    raw = read_json(path, {})
    if "profiles" not in raw:
        legacy = {k: raw.get(k, v) for k, v in DEFAULT_PROFILE.items()}
        if "src" in raw:
            legacy["src_dirs"] = [raw["src"]] if raw["src"] else []
        raw = {"version": APP_VERSION, "active_profile": "默认", "profiles": {"默认": legacy},
               "theme": raw.get("theme", "light")}
    profiles = raw.get("profiles")
    if not isinstance(profiles, dict) or not profiles:
        profiles = {"默认": dict(DEFAULT_PROFILE)}
    profiles = {str(name): clean_profile(p) for name, p in profiles.items()}
    active = raw.get("active_profile", "默认")
    if active not in profiles:
        active = next(iter(profiles))
    theme = raw.get("theme", "light")
    if theme not in THEMES:
        theme = "light"
    return {"version": APP_VERSION, "active_profile": active, "profiles": profiles, "theme": theme}


def save_config(data, path=None):
    return write_json(path or CONFIG_PATH, data)


def load_history(path=None):
    raw = read_json(path or HISTORY_PATH, {})
    ops = raw.get("operations")
    if not isinstance(ops, list):
        return []
    result = []
    for op in ops:
        if not isinstance(op, dict) or not isinstance(op.get("moves"), list):
            continue
        moves = []
        for pair in op["moves"]:
            if isinstance(pair, (list, tuple)) and len(pair) == 2:
                moves.append([pair[0], pair[1]])
        if moves:
            result.append({
                "id": str(op.get("id", "")),
                "time": str(op.get("time", "")),
                "moves": moves,
                "copy_mode": bool(op.get("copy_mode", False)),
                "undone": bool(op.get("undone", False)),
            })
    return result[-10:]


def save_history(operations, path=None):
    return write_json(path or HISTORY_PATH, {"version": 1, "operations": operations[-10:]})


def write_failure_csv(rows):
    path = os.path.join(BASE_DIR, f"失败清单_{datetime.now():%Y%m%d_%H%M%S}.csv")
    try:
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["来源文件", "目标文件", "失败原因"])
            writer.writerows(rows)
        return path
    except OSError:
        return ""


def scan_files(src_dirs, exts, recursive, out_dir, min_bytes, max_bytes,
               exclude_dirs, name_pattern, use_regex, mtime_from, mtime_to,
               include_hidden, include_empty, cancel_event=None, progress_cb=None):
    found = []
    excluded = set(exclude_dirs or [])
    out_abs = os.path.abspath(out_dir) if out_dir else None
    processed = 0

    def accept(path, name):
        if os.path.splitext(name)[1].lstrip(".").lower() not in exts:
            return False
        if not include_hidden and is_hidden(path, name):
            return False
        try:
            info = os.stat(path)
        except OSError:
            return False
        size = info.st_size
        if not include_empty and size == 0:
            return False
        if min_bytes is not None and size < min_bytes:
            return False
        if max_bytes is not None and size > max_bytes:
            return False
        if mtime_from is not None and info.st_mtime < mtime_from:
            return False
        if mtime_to is not None and info.st_mtime > mtime_to:
            return False
        if name_pattern:
            if use_regex:
                if not name_pattern.search(name):
                    return False
            elif name_pattern.lower() not in name.lower():
                return False
        return True

    for src_dir in src_dirs:
        if cancel_event and cancel_event.is_set():
            break
        src_abs = os.path.abspath(src_dir)
        if not os.path.isdir(src_abs):
            continue
        if recursive:
            walker = os.walk(src_abs)
            for root, dirs, files in walker:
                if cancel_event and cancel_event.is_set():
                    break
                if out_abs:
                    dirs[:] = [d for d in dirs if not is_subpath(os.path.join(root, d), out_abs)]
                dirs[:] = [d for d in dirs if d.lower() not in excluded and (include_hidden or not d.startswith("."))]
                for name in files:
                    if cancel_event and cancel_event.is_set():
                        break
                    processed += 1
                    path = os.path.join(root, name)
                    if accept(path, name):
                        found.append((path, src_abs))
                    if progress_cb and processed % 200 == 0:
                        progress_cb(processed)
        else:
            for name in os.listdir(src_abs):
                if cancel_event and cancel_event.is_set():
                    break
                processed += 1
                path = os.path.join(src_abs, name)
                if os.path.isfile(path) and accept(path, name):
                    found.append((path, src_abs))
                if progress_cb and processed % 200 == 0:
                    progress_cb(processed)
    if progress_cb:
        progress_cb(processed)
    return found


def dedupe_files(files, cancel_event=None):
    seen = {}
    unique = []
    for path, root in files:
        if cancel_event and cancel_event.is_set():
            break
        try:
            size = os.path.getsize(path)
            key = (size, file_hash(path))
        except OSError:
            continue
        if key in seen:
            continue
        seen[key] = path
        unique.append((path, root))
    return unique, len(files) - len(unique)


def safe_component(text):
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(text))
    text = text.strip().strip(".")
    return text or "未分类"


def type_category(ext):
    ext = (ext or "").lower()
    for category, exts in TYPE_CATEGORIES.items():
        if ext in exts:
            return category
    return "其他"


def size_bucket(size):
    size = size or 0
    if size < 1024 ** 2:
        return "小于1MB"
    if size < 10 * 1024 ** 2:
        return "1-10MB"
    if size < 100 * 1024 ** 2:
        return "10-100MB"
    return "大于100MB"


def first_initial(name):
    ch = (name or "?")[0].upper()
    if ch.isdigit():
        return "0-9"
    if "A" <= ch <= "Z":
        return ch
    if "\u4e00" <= ch <= "\u9fff":
        return "汉字"
    return "其他"


def render_template(template, values):
    def replace(match):
        key = match.group(1)
        return safe_component(values.get(key, match.group(0)))
    rendered = re.sub(r"\{(\w+)\}", replace, template or DEFAULT_TEMPLATE)
    parts = [safe_component(part) for part in rendered.split("/") if part.strip()]
    return os.path.join(*parts) if parts else "未分类"


def plan_targets(files, out_dir, mode, organize, template=None):
    used = set()
    plan = []
    for src, root in files:
        name = os.path.basename(src)
        try:
            rel = os.path.relpath(src, root)
        except ValueError:
            rel = name
        try:
            info = os.stat(src)
            mtime = datetime.fromtimestamp(info.st_mtime)
            ctime = datetime.fromtimestamp(info.st_ctime)
            size = info.st_size
        except OSError:
            mtime = ctime = datetime.now()
            size = 0
        ext = os.path.splitext(name)[1].lstrip(".").lower() or "无后缀"
        values = {
            "year": mtime.strftime("%Y"),
            "yearmonth": mtime.strftime("%Y-%m"),
            "yearmonthday": mtime.strftime("%Y-%m-%d"),
            "month": mtime.strftime("%m"),
            "ctimeyear": ctime.strftime("%Y"),
            "ctimemonth": ctime.strftime("%Y-%m"),
            "ext": ext,
            "type": type_category(ext),
            "size": size_bucket(size),
            "source": os.path.basename(root) or "未分类",
            "initial": first_initial(name),
            "name": os.path.splitext(name)[0],
        }
        if organize == "保留相对目录":
            dest = os.path.join(out_dir, rel)
        elif organize == "自定义模板":
            dest = os.path.join(out_dir, render_template(template, values), name)
        elif organize == "按后缀分类":
            dest = os.path.join(out_dir, ext, name)
        elif organize == "按类型大类":
            dest = os.path.join(out_dir, type_category(ext), name)
        elif organize == "按年归档":
            dest = os.path.join(out_dir, mtime.strftime("%Y"), name)
        elif organize == "按年月归档":
            dest = os.path.join(out_dir, mtime.strftime("%Y-%m"), name)
        elif organize == "按年月日归档":
            dest = os.path.join(out_dir, mtime.strftime("%Y-%m-%d"), name)
        elif organize == "按创建年月":
            dest = os.path.join(out_dir, ctime.strftime("%Y-%m"), name)
        elif organize == "按来源目录":
            dest = os.path.join(out_dir, os.path.basename(root) or "未分类", name)
        elif organize == "按大小区间":
            dest = os.path.join(out_dir, size_bucket(size), name)
        elif organize == "按文件名首字符":
            dest = os.path.join(out_dir, first_initial(name), name)
        else:
            dest = os.path.join(out_dir, name)
        if norm(src) == norm(dest):
            plan.append((src, None, rel))
            continue
        if mode == "skip":
            if norm(dest) in used or os.path.exists(dest):
                plan.append((src, None, rel))
                continue
            used.add(norm(dest))
        elif mode == "suffix":
            base, suffix = os.path.splitext(dest)
            index = 1
            while norm(dest) in used or os.path.exists(dest):
                dest = f"{base}_{index}{suffix}"
                index += 1
            used.add(norm(dest))
        plan.append((src, dest, rel))
    return plan


def install_windows_dnd(win, callback):
    if os.name != "nt":
        return lambda: None
    try:
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32
        hwnd = wintypes.HWND(int(win.frame(), 16))
        wm_dropfiles = 0x0233
        gwlp_wndproc = -4
        lresult = ctypes.c_ssize_t
        wndproc_type = ctypes.WINFUNCTYPE(lresult, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)

        user32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
        user32.SetWindowLongPtrW.restype = ctypes.c_void_p
        user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.CallWindowProcW.restype = lresult
        shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
        shell32.DragQueryFileW.restype = wintypes.UINT
        shell32.DragFinish.argtypes = [ctypes.c_void_p]
        shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]

        state = {"old": None, "proc": None}

        def handler(h, msg, wp, lp):
            if msg == wm_dropfiles:
                drop = ctypes.c_void_p(lp)
                count = shell32.DragQueryFileW(drop, 0xFFFFFFFF, None, 0)
                for i in range(count):
                    buf = ctypes.create_unicode_buffer(32768)
                    shell32.DragQueryFileW(drop, i, buf, 32768)
                    if os.path.isdir(buf.value):
                        win.after(0, callback, buf.value)
                shell32.DragFinish(drop)
                return 0
            return user32.CallWindowProcW(state["old"], h, msg, wp, lp)

        state["proc"] = wndproc_type(handler)
        state["old"] = user32.SetWindowLongPtrW(hwnd, gwlp_wndproc, ctypes.cast(state["proc"], ctypes.c_void_p).value)
        shell32.DragAcceptFiles(hwnd, True)

        def uninstall():
            try:
                shell32.DragAcceptFiles(hwnd, False)
                user32.SetWindowLongPtrW(hwnd, gwlp_wndproc, state["old"])
                state["proc"] = None
            except Exception:
                pass

        return uninstall
    except Exception:
        return lambda: None


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        self.geometry("1020x710")
        self.minsize(900, 580)

        self.msg_queue = queue.Queue()
        self.config = load_config()
        self.theme = self.config["theme"]
        self.current_profile = self.config["active_profile"]
        self.history = load_history()
        self.plan = []
        self.plan_stats = {}
        self.last_cfg = None
        self.running = False
        self.operation = ""
        self.cancel_event = threading.Event()
        self.insert_token = 0
        self._sort_reverse = {}
        self._last_profile_before_switch = self.current_profile

        self._setup_style()
        self._build_ui()
        self.profile_box.config(values=list(self.config["profiles"]))
        self.profile_var.set(self.current_profile)
        self._apply_profile(self.config["profiles"][self.current_profile])
        self._apply_theme(self.theme)
        self._refresh_history_buttons()
        self._dnd_uninstall = install_windows_dnd(self, self._add_source_dir)

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind_all("<F5>", lambda e: self.scan())
        self.bind_all("<Control-Return>", lambda e: self.move())
        self.after(80, self._drain_queue)

        ready = "准备就绪。可添加多个来源目录，设置过滤条件后扫描预览。"
        if os.path.exists(CONFIG_PATH):
            ready += "（已加载上次配置）"
        self._log_line(ready)

    def _setup_style(self):
        self.style = ttk.Style(self)
        self.style.theme_use("clam")

    def _apply_theme(self, theme):
        self.theme = theme if theme in THEMES else "light"
        c = THEMES[self.theme]
        s = self.style
        s.configure(".", font=("Microsoft YaHei UI", 9), background=c["bg"], foreground=c["fg"])
        s.configure("TFrame", background=c["bg"])
        s.configure("Card.TFrame", background=c["card"], bordercolor=c["border"], borderwidth=1, relief="flat")
        s.configure("Soft.TFrame", background=c["card_alt"], bordercolor=c["border"], borderwidth=1, relief="flat")
        s.configure("TLabel", background=c["card"], foreground=c["fg"])
        s.configure("Head.TLabel", background=c["bg"], foreground=c["fg"], font=("Microsoft YaHei UI", 14, "bold"))
        s.configure("Sub.TLabel", background=c["bg"], foreground=c["muted"], font=("Microsoft YaHei UI", 9))
        s.configure("Section.TLabel", background=c["card"], foreground=c["fg"], font=("Microsoft YaHei UI", 9, "bold"))
        s.configure("Hint.TLabel", background=c["card"], foreground=c["hint"], font=("Microsoft YaHei UI", 8))
        s.configure("Chip.TLabel", background=c["accent_surface"], foreground=c["accent"],
                    padding=(7, 2), font=("Microsoft YaHei UI", 9))
        s.configure("TButton", background=c["card"], foreground=c["fg"], bordercolor=c["border"],
                    padding=(8, 3), font=("Microsoft YaHei UI", 9))
        s.map("TButton", background=[("active", c["heading"])], bordercolor=[("focus", c["accent"])])
        s.configure("Accent.TButton", background=c["accent"], foreground=c["accent_text"],
                    bordercolor=c["accent"], padding=(10, 4), font=("Microsoft YaHei UI", 9, "bold"))
        s.map("Accent.TButton", background=[("active", c["accent_active"]), ("disabled", c["accent_disabled"])])
        s.configure("TEntry", fieldbackground=c["entry"], foreground=c["fg"], bordercolor=c["border"], padding=4)
        s.configure("TCombobox", fieldbackground=c["entry"], foreground=c["fg"],
                    bordercolor=c["border"], arrowcolor=c["muted"], padding=3)
        s.map("TCombobox", fieldbackground=[("readonly", c["entry"])],
              foreground=[("readonly", c["fg"])], bordercolor=[("focus", c["accent"])])
        s.configure("TCheckbutton", background=c["card"], foreground=c["fg"],
                    indicatorbackground=c["entry"], indicatorforeground=c["accent"])
        s.configure("TLabelframe", background=c["card"], foreground=c["fg"], bordercolor=c["border"])
        s.configure("TLabelframe.Label", background=c["card"], foreground=c["fg"], font=("Microsoft YaHei UI", 9))
        s.configure("Treeview", background=c["card"], fieldbackground=c["card"], foreground=c["fg"],
                    bordercolor=c["border"], rowheight=22, font=("Microsoft YaHei UI", 9))
        s.configure("Treeview.Heading", background=c["heading"], foreground=c["muted"],
                    bordercolor=c["border"], padding=(5, 3), font=("Microsoft YaHei UI", 9))
        s.map("Treeview", background=[("selected", c["select"])], foreground=[("selected", c["fg"])])
        s.configure("TProgressbar", background=c["accent"], troughcolor=c["heading"],
                    bordercolor=c["border"], lightcolor=c["accent"], darkcolor=c["accent"], thickness=5)

        self.configure(bg=c["bg"])
        if hasattr(self, "canvas"):
            self.canvas.configure(bg=c["bg"])
        if hasattr(self, "accent_bar"):
            self.accent_bar.configure(bg=c["accent"])
        for widget in getattr(self, "tk_containers", []):
            try:
                widget.configure(bg=c["bg"] if widget is self.root_frame else c["card"])
            except Exception:
                pass
        if hasattr(self, "log_title"):
            self.log_title.configure(bg=c["card"], fg=c["fg"])
        if hasattr(self, "log"):
            self.log.configure(bg=c["card_alt"], fg=c["log"], insertbackground=c["fg"])
        if hasattr(self, "src_list"):
            self.src_list.configure(bg=c["entry"], fg=c["fg"], highlightbackground=c["border"])
        if hasattr(self, "tree"):
            self.tree.tag_configure("oddrow", background=c["odd"])

    def _build_ui(self):
        c = THEMES[self.theme]
        self.accent_bar = tk.Frame(self, bg=c["accent"], height=2)
        self.accent_bar.pack(fill="x", side="top")
        self.canvas = tk.Canvas(self, bg=c["bg"], highlightthickness=0)
        self.vscroll = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vscroll.set)
        self.vscroll.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.root_frame = tk.Frame(self.canvas, bg=c["bg"], padx=14, pady=10)
        self.canvas_window = self.canvas.create_window((0, 0), window=self.root_frame, anchor="nw")
        self.root_frame.bind("<Configure>", self._on_content_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.bind_all("<MouseWheel>", self._on_mousewheel)
        self.tk_containers = [self.root_frame]

        profile_bar = ttk.Frame(self.root_frame, style="Soft.TFrame", padding=(9, 6))
        profile_bar.pack(fill="x", pady=(0, 6))
        ttk.Label(profile_bar, text="当前方案", style="Chip.TLabel").pack(side="left", padx=(0, 8))
        self.profile_var = tk.StringVar()
        self.profile_box = ttk.Combobox(profile_bar, textvariable=self.profile_var, state="readonly", width=18)
        self.profile_box.pack(side="left")
        self.profile_box.bind("<<ComboboxSelected>>", self._on_profile_change)
        ttk.Button(profile_bar, text="保存方案", command=self._save_current_profile).pack(side="left", padx=(8, 0))
        ttk.Button(profile_bar, text="另存为", command=self._save_profile_as).pack(side="left", padx=(4, 0))
        ttk.Button(profile_bar, text="删除", command=self._delete_profile).pack(side="left", padx=(4, 0))
        self.theme_btn = ttk.Button(profile_bar, text="深色" if self.theme == "light" else "浅色",
                                    command=self.toggle_theme, width=7)
        self.theme_btn.pack(side="right")
        ttk.Button(profile_bar, text="打赏", command=self._show_donate, width=7).pack(side="right", padx=6)
        ttk.Button(profile_bar, text="关于", command=self._show_about, width=7).pack(side="right")

        card = ttk.Frame(self.root_frame, style="Card.TFrame", padding=11)
        card.pack(fill="x")

        ttk.Label(card, text="来源目录（可多个，支持拖入窗口）", style="Section.TLabel").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 4))
        self.src_list = tk.Listbox(card, height=2, selectmode="extended", bg=c["entry"], fg=c["fg"],
                                   relief="flat", highlightbackground=c["border"], font=("Microsoft YaHei UI", 9))
        self.src_list.grid(row=1, column=0, columnspan=2, sticky="ew", padx=(0, 8))
        src_actions = ttk.Frame(card, style="Card.TFrame")
        src_actions.grid(row=1, column=2, sticky="ew")
        ttk.Button(src_actions, text="添加", command=self._pick_sources, width=7).pack(side="left", padx=(0, 4))
        ttk.Button(src_actions, text="移除", command=self._remove_sources, width=7).pack(side="left")

        ttk.Label(card, text="输出目录", style="Section.TLabel").grid(row=2, column=0, sticky="w", pady=(8, 4))
        self.out_var = tk.StringVar()
        ttk.Entry(card, textvariable=self.out_var).grid(row=3, column=0, columnspan=2, sticky="ew", padx=(0, 8))
        ttk.Button(card, text="选择…", command=self._pick_output).grid(row=3, column=2, sticky="ew")

        ttk.Label(card, text="文件后缀（逗号/空格分隔，不带点也可以）", style="Section.TLabel").grid(
            row=4, column=0, sticky="w", pady=(8, 4))
        self.ext_var = tk.StringVar()
        ttk.Entry(card, textvariable=self.ext_var).grid(row=5, column=0, columnspan=2, sticky="ew", padx=(0, 8))
        self.preset_var = tk.StringVar(value="常用后缀预设")
        preset = ttk.Combobox(card, textvariable=self.preset_var, values=PRESETS, state="readonly", width=18)
        preset.grid(row=5, column=2, sticky="ew")
        preset.bind("<<ComboboxSelected>>", lambda e: (self.ext_var.set(self.preset_var.get()),
                                                       self.preset_var.set("常用后缀预设")))
        ttk.Label(card, text="后缀不区分大小写；输出目录若位于来源目录内会自动跳过。", style="Hint.TLabel").grid(
            row=6, column=0, columnspan=3, sticky="w", pady=(3, 0))

        ttk.Label(card, text="文件大小过滤（留空表示不限）", style="Section.TLabel").grid(
            row=7, column=0, columnspan=3, sticky="w", pady=(8, 4))
        size_frame = ttk.Frame(card, style="Card.TFrame")
        size_frame.grid(row=8, column=0, columnspan=3, sticky="ew")
        self.min_size_var = tk.StringVar()
        self.max_size_var = tk.StringVar()
        self.size_unit_var = tk.StringVar()
        ttk.Label(size_frame, text="最小").pack(side="left")
        ttk.Entry(size_frame, textvariable=self.min_size_var, width=8).pack(side="left", padx=(4, 10))
        ttk.Label(size_frame, text="最大").pack(side="left")
        ttk.Entry(size_frame, textvariable=self.max_size_var, width=8).pack(side="left", padx=(4, 10))
        ttk.Label(size_frame, text="单位").pack(side="left")
        ttk.Combobox(size_frame, textvariable=self.size_unit_var, values=list(SIZE_UNITS),
                     state="readonly", width=6).pack(side="left", padx=(4, 0))

        self.recursive_var = tk.BooleanVar()
        self.mode_var = tk.StringVar()
        self.organize_var = tk.StringVar()
        ttk.Checkbutton(card, text="包含子目录", variable=self.recursive_var).grid(row=9, column=0, sticky="w", pady=(8, 0))
        ttk.Label(card, text="同名处理", style="Hint.TLabel").grid(row=9, column=1, sticky="e", pady=(8, 0))
        ttk.Combobox(card, textvariable=self.mode_var, state="readonly", values=MODES, width=18).grid(
            row=9, column=2, sticky="ew", pady=(8, 0))
        ttk.Label(card, text="输出分类", style="Hint.TLabel").grid(row=10, column=0, sticky="w", pady=(5, 0))
        ttk.Combobox(card, textvariable=self.organize_var, state="readonly",
                     values=ORGANIZE_MODES, width=20).grid(row=10, column=1, columnspan=2, sticky="w", pady=(5, 0))
        self.organize_var.trace_add("write", lambda *_: self._on_organize_change())

        self.template_var = tk.StringVar(value=DEFAULT_TEMPLATE)
        self.template_label = ttk.Label(card, text="分类模板", style="Hint.TLabel")
        self.template_entry = ttk.Entry(card, textvariable=self.template_var)
        self.template_label.grid(row=11, column=0, sticky="w", pady=(4, 0))
        self.template_entry.grid(row=11, column=1, columnspan=2, sticky="ew", pady=(4, 0))
        self.template_hint = ttk.Label(
            card, text="可用变量：{year} {yearmonth} {yearmonthday} {ext} {type} {size} {source} {initial}；用 / 分隔多级目录。",
            style="Hint.TLabel")
        self.template_hint.grid(row=12, column=0, columnspan=3, sticky="w", pady=(3, 0))
        self.template_label.grid_remove()
        self.template_entry.grid_remove()
        self.template_hint.grid_remove()
        self.template_row_visible = False

        self.advanced_frame = ttk.LabelFrame(card, text="高级过滤与选项", padding=9, style="Card.TFrame")
        self.advanced_frame.grid(row=13, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        self.advanced_visible = False
        self.advanced_frame.grid_remove()

        self.name_filter_var = tk.StringVar()
        self.use_regex_var = tk.BooleanVar()
        self.mtime_from_var = tk.StringVar()
        self.mtime_to_var = tk.StringVar()
        self.exclude_dirs_var = tk.StringVar()
        self.include_hidden_var = tk.BooleanVar()
        self.include_empty_var = tk.BooleanVar()
        self.copy_mode_var = tk.BooleanVar()
        self.dedupe_var = tk.BooleanVar()

        ttk.Label(self.advanced_frame, text="文件名包含/正则").grid(row=0, column=0, sticky="w")
        ttk.Entry(self.advanced_frame, textvariable=self.name_filter_var, width=24).grid(row=0, column=1, sticky="ew", padx=(6, 10))
        ttk.Checkbutton(self.advanced_frame, text="正则", variable=self.use_regex_var).grid(row=0, column=2, sticky="w")
        ttk.Label(self.advanced_frame, text="修改时间从").grid(row=1, column=0, sticky="w", pady=(5, 0))
        ttk.Entry(self.advanced_frame, textvariable=self.mtime_from_var, width=14).grid(row=1, column=1, sticky="w", padx=(6, 10), pady=(5, 0))
        ttk.Label(self.advanced_frame, text="到（YYYY-MM-DD）").grid(row=1, column=2, sticky="w", pady=(5, 0))
        ttk.Entry(self.advanced_frame, textvariable=self.mtime_to_var, width=14).grid(row=1, column=3, sticky="w", pady=(5, 0))
        ttk.Label(self.advanced_frame, text="排除目录名").grid(row=2, column=0, sticky="w", pady=(5, 0))
        ttk.Entry(self.advanced_frame, textvariable=self.exclude_dirs_var).grid(row=2, column=1, columnspan=3, sticky="ew", padx=(6, 0), pady=(5, 0))
        ttk.Checkbutton(self.advanced_frame, text="包含隐藏文件", variable=self.include_hidden_var).grid(row=3, column=0, sticky="w", pady=(7, 0))
        ttk.Checkbutton(self.advanced_frame, text="包含空文件", variable=self.include_empty_var).grid(row=3, column=1, sticky="w", pady=(7, 0))
        ttk.Checkbutton(self.advanced_frame, text="复制而非移动", variable=self.copy_mode_var).grid(row=3, column=2, sticky="w", pady=(7, 0))
        ttk.Checkbutton(self.advanced_frame, text="内容去重", variable=self.dedupe_var).grid(row=3, column=3, sticky="w", pady=(7, 0))
        self.advanced_frame.columnconfigure(1, weight=1)
        self.advanced_frame.columnconfigure(3, weight=1)

        card.columnconfigure(0, weight=1)
        card.columnconfigure(1, weight=1)
        card.columnconfigure(2, minsize=130)

        actions = ttk.Frame(self.root_frame)
        actions.pack(fill="x", pady=(9, 6))
        self.scan_btn = ttk.Button(actions, text="扫描文件 (F5)", command=self.scan, style="Accent.TButton")
        self.scan_btn.pack(side="left")
        self.dry_btn = ttk.Button(actions, text="仅预览", command=lambda: self.scan(dry=True))
        self.dry_btn.pack(side="left", padx=6)
        self.move_btn = ttk.Button(actions, text="执行整理", command=self.move, style="Accent.TButton", state="disabled")
        self.move_btn.pack(side="left")
        self.cancel_btn = ttk.Button(actions, text="取消", command=self.cancel, state="disabled")
        self.cancel_btn.pack(side="left", padx=6)
        self.undo_btn = ttk.Button(actions, text="撤销", command=self.undo, state="disabled")
        self.undo_btn.pack(side="left", padx=6)
        self.redo_btn = ttk.Button(actions, text="重做", command=self.redo, state="disabled")
        self.redo_btn.pack(side="left", padx=6)
        self.advanced_btn = ttk.Button(actions, text="高级过滤 ▾", command=self.toggle_advanced)
        self.advanced_btn.pack(side="left", padx=6)
        ttk.Button(actions, text="打开输出目录", command=self.open_output).pack(side="left", padx=6)
        self.count_var_label = ttk.Label(actions, text="尚未扫描", style="Chip.TLabel")
        self.count_var_label.pack(side="right")

        list_card = ttk.Frame(self.root_frame, style="Card.TFrame", padding=7)
        list_card.pack(fill="both", expand=True)
        cols = ("src", "rel", "size", "dest", "size_b")
        self.tree = ttk.Treeview(list_card, columns=cols, displaycolumns=("src", "rel", "size", "dest"),
                                 show="headings", selectmode="browse", height=3)
        headings = [("src", "来源文件", 290, "w"), ("rel", "相对路径", 190, "w"),
                    ("size", "大小", 80, "e"), ("dest", "整理后", 300, "w")]
        for key, text, width, anchor in headings:
            self.tree.heading(key, text=text, command=lambda k=key: self._sort_tree(k))
            self.tree.column(key, width=width, anchor=anchor)
        self.tree.column("size_b", width=0, stretch=False)
        tree_scroll = ttk.Scrollbar(list_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        tree_scroll.pack(side="right", fill="y")
        self.tree_menu = tk.Menu(self, tearoff=0)
        self.tree_menu.add_command(label="打开所在文件夹", command=self._open_selected_folder)
        self.tree_menu.add_command(label="复制完整路径", command=self._copy_selected_path)
        self.tree.bind("<Button-3>", self._show_tree_menu)

        log_card = ttk.Frame(self.root_frame, style="Card.TFrame", padding=6)
        log_card.pack(fill="x", pady=(7, 0))
        self.log_title = tk.Label(log_card, text="操作日志", bg=c["card"], fg=c["fg"],
                                  font=("Microsoft YaHei UI", 9, "bold"))
        self.log_title.pack(anchor="w", pady=(0, 3))
        self.log = tk.Text(log_card, height=2, wrap="word", bg=c["card"], fg=c["log"],
                           relief="flat", font=("Microsoft YaHei UI", 9))
        self.log.pack(side="left", fill="both", expand=True)
        log_scroll = ttk.Scrollbar(log_card, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side="right", fill="y")

        self.progress = ttk.Progressbar(self.root_frame, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(5, 0))

    def _on_content_configure(self, event):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self._update_scrollbar()

    def _on_canvas_configure(self, event):
        self.canvas.itemconfig(self.canvas_window, width=event.width)
        self._update_scrollbar()

    def _update_scrollbar(self):
        if getattr(self, "_scrollbar_busy", False):
            return
        self._scrollbar_busy = True
        try:
            self.canvas.update_idletasks()
            needed = self.root_frame.winfo_reqheight() > self.canvas.winfo_height() + 2
            mapped = bool(self.vscroll.winfo_ismapped())
            if needed and not mapped:
                self.vscroll.pack(side="right", fill="y", before=self.canvas)
            elif not needed and mapped:
                self.vscroll.pack_forget()
        finally:
            self._scrollbar_busy = False

    def _on_mousewheel(self, event):
        widget = event.widget
        if isinstance(widget, (tk.Text, tk.Listbox)):
            return
        if widget.winfo_class() in ("Treeview", "TCombobox"):
            return
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _log_line(self, text):
        self.log.insert("end", text + "\n")
        self.log.see("end")

    def _source_dirs(self):
        return [self.src_list.get(i) for i in range(self.src_list.size())]

    def _add_source_dir(self, path):
        if not path or not os.path.isdir(path):
            return
        path = os.path.normpath(path)
        for i in range(self.src_list.size()):
            if norm(self.src_list.get(i)) == norm(path):
                return
        self.src_list.insert("end", path)

    def _pick_sources(self):
        initial = self._source_dirs()
        path = filedialog.askdirectory(title="选择来源目录", initialdir=initial[0] if initial else None)
        if path:
            self._add_source_dir(path)

    def _remove_sources(self):
        for i in reversed(self.src_list.curselection()):
            self.src_list.delete(i)

    def _pick_output(self):
        path = filedialog.askdirectory(title="选择输出目录", initialdir=self.out_var.get() or None)
        if path:
            self.out_var.set(os.path.normpath(path))

    def _collect_profile(self):
        return {
            "src_dirs": self._source_dirs(),
            "out": self.out_var.get().strip(),
            "ext": self.ext_var.get().strip(),
            "min_size": self.min_size_var.get().strip(),
            "max_size": self.max_size_var.get().strip(),
            "size_unit": self.size_unit_var.get(),
            "recursive": bool(self.recursive_var.get()),
            "mode": self.mode_var.get(),
            "exclude_dirs": self.exclude_dirs_var.get().strip(),
            "name_filter": self.name_filter_var.get().strip(),
            "use_regex": bool(self.use_regex_var.get()),
            "mtime_from": self.mtime_from_var.get().strip(),
            "mtime_to": self.mtime_to_var.get().strip(),
            "include_hidden": bool(self.include_hidden_var.get()),
            "include_empty": bool(self.include_empty_var.get()),
            "organize": self.organize_var.get(),
            "organize_template": self.template_var.get().strip() or DEFAULT_TEMPLATE,
            "copy_mode": bool(self.copy_mode_var.get()),
            "dedupe": bool(self.dedupe_var.get()),
        }

    def _apply_profile(self, profile):
        p = clean_profile(profile)
        self.src_list.delete(0, "end")
        for path in p["src_dirs"]:
            self.src_list.insert("end", path)
        self.out_var.set(p["out"])
        self.ext_var.set(p["ext"])
        self.min_size_var.set(p["min_size"])
        self.max_size_var.set(p["max_size"])
        self.size_unit_var.set(p["size_unit"])
        self.recursive_var.set(p["recursive"])
        self.mode_var.set(p["mode"])
        self.exclude_dirs_var.set(p["exclude_dirs"])
        self.name_filter_var.set(p["name_filter"])
        self.use_regex_var.set(p["use_regex"])
        self.mtime_from_var.set(p["mtime_from"])
        self.mtime_to_var.set(p["mtime_to"])
        self.include_hidden_var.set(p["include_hidden"])
        self.include_empty_var.set(p["include_empty"])
        self.template_var.set(p["organize_template"])
        self.organize_var.set(p["organize"])
        self._on_organize_change()
        self.copy_mode_var.set(p["copy_mode"])
        self.dedupe_var.set(p["dedupe"])
        self.move_btn.config(text="执行复制" if p["copy_mode"] else "执行整理")

    def _save_current_profile(self, quiet=False):
        self.config["profiles"][self.current_profile] = self._collect_profile()
        self.config["active_profile"] = self.current_profile
        self.config["theme"] = self.theme
        if not save_config(self.config) and not quiet:
            self._log_line("提示：配置保存失败，请检查程序目录是否可写。")

    def _save_profile_as(self):
        name = simpledialog.askstring(APP_TITLE, "新方案名称：", parent=self)
        if not name or not name.strip():
            return
        name = name.strip()
        self.config["profiles"][name] = self._collect_profile()
        self.config["active_profile"] = name
        self.current_profile = name
        self.profile_box.config(values=list(self.config["profiles"]))
        self.profile_var.set(name)
        self._save_current_profile()
        self._log_line(f"已保存方案：{name}")

    def _delete_profile(self):
        if len(self.config["profiles"]) <= 1:
            messagebox.showinfo(APP_TITLE, "至少需要保留一个方案。")
            return
        name = self.profile_var.get()
        if not messagebox.askyesno(APP_TITLE, f"删除方案「{name}」？当前界面设置不会丢失。"):
            return
        self.config["profiles"].pop(name, None)
        self.current_profile = next(iter(self.config["profiles"]))
        self.config["active_profile"] = self.current_profile
        self.profile_box.config(values=list(self.config["profiles"]))
        self.profile_var.set(self.current_profile)
        self._apply_profile(self.config["profiles"][self.current_profile])
        self._save_current_profile(quiet=True)

    def _on_profile_change(self, event=None):
        target = self.profile_var.get()
        if target not in self.config["profiles"] or target == self.current_profile:
            return
        self.config["profiles"][self._last_profile_before_switch] = self._collect_profile()
        self.current_profile = target
        self._last_profile_before_switch = target
        self.config["active_profile"] = target
        self._apply_profile(self.config["profiles"][target])
        self._save_current_profile(quiet=True)
        self._log_line(f"已切换方案：{target}")

    def toggle_theme(self):
        new_theme = "dark" if self.theme == "light" else "light"
        self._apply_theme(new_theme)
        self.config["theme"] = self.theme
        self.theme_btn.config(text="浅色" if self.theme == "dark" else "深色")
        self._save_current_profile(quiet=True)

    def _center_window(self, win):
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry(f"+{max(0, x)}+{max(0, y)}")

    def _show_about(self):
        c = THEMES[self.theme]
        win = tk.Toplevel(self)
        win.title("关于")
        win.configure(bg=c["bg"])
        win.resizable(False, False)
        win.transient(self)
        icon_path = os.path.join(BASE_DIR, "app.ico")
        if os.path.exists(icon_path):
            try:
                win.iconbitmap(icon_path)
            except Exception:
                pass

        outer = tk.Frame(win, bg=c["bg"], padx=12, pady=12)
        outer.pack(fill="both", expand=True)
        card = ttk.Frame(outer, style="Card.TFrame", padding=16)
        card.pack(fill="both", expand=True)
        card.columnconfigure(1, weight=1)

        tk.Label(card, text=APP_TITLE, bg=c["card"], fg=c["fg"],
                 font=("Microsoft YaHei UI", 15, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        tk.Label(card, text="本地文件归档工具", bg=c["card"], fg=c["muted"],
                 font=("Microsoft YaHei UI", 9)).grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 12))
        ttk.Separator(card, orient="horizontal").grid(row=2, column=0, columnspan=2, sticky="ew", pady=(0, 10))

        rows = [
            ("版本", f"{APP_VERSION}.0"),
            ("发布日期", RELEASE_DATE),
            ("官方网站", WEBSITE_URL),
            ("运行环境", "Windows · 本地运行，无需联网"),
        ]
        for i, (key, value) in enumerate(rows, start=3):
            tk.Label(card, text=key, bg=c["card"], fg=c["hint"], width=8, anchor="w",
                     font=("Microsoft YaHei UI", 9)).grid(row=i, column=0, sticky="w", pady=3)
            tk.Label(card, text=value, bg=c["card"], fg=c["fg"], anchor="w",
                     font=("Microsoft YaHei UI", 9)).grid(row=i, column=1, sticky="w", pady=3)

        ttk.Separator(card, orient="horizontal").grid(row=7, column=0, columnspan=2, sticky="ew", pady=(12, 8))
        tk.Label(card, text=f"{COPYRIGHT} · 本地处理，不上传任何数据", bg=c["card"], fg=c["hint"],
                 font=("Microsoft YaHei UI", 8)).grid(row=8, column=0, columnspan=2, sticky="w")

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=(10, 0))
        ttk.Button(actions, text="复制官网", command=lambda: (self.clipboard_clear(),
                                                            self.clipboard_append(WEBSITE_URL))).pack(side="left")
        ttk.Button(actions, text="关闭", command=win.destroy).pack(side="right")
        ttk.Button(actions, text="打开官网", style="Accent.TButton",
                   command=lambda: webbrowser.open(WEBSITE_URL)).pack(side="right", padx=6)

        self._center_window(win)
        win.grab_set()

    def _show_donate(self):
        if not os.path.exists(DONATE_QR_PATH):
            messagebox.showwarning(APP_TITLE, f"未找到二维码图片：{DONATE_QR_PATH}", parent=self)
            return
        win = tk.Toplevel(self)
        win.title("支持开发者")
        win.configure(bg=THEMES[self.theme]["bg"])
        win.resizable(False, False)
        win.transient(self)

        card = ttk.Frame(win, style="Card.TFrame", padding=14)
        card.pack(fill="both", expand=True)
        ttk.Label(card, text="扫码打赏", style="Section.TLabel").pack()

        try:
            photo = tk.PhotoImage(file=DONATE_QR_PATH)
            longest = max(photo.width(), photo.height())
            scale = max(1, (longest + 359) // 360)
            if scale > 1:
                photo = photo.subsample(scale, scale)
            self.donate_photo = photo
            ttk.Label(card, image=photo).pack(pady=(9, 6))
        except Exception as exc:
            ttk.Label(card, text=f"二维码读取失败：{exc}", style="Hint.TLabel").pack(pady=12)

        ttk.Label(card, text="替换程序目录下的 打赏.png 即可更换二维码。",
                  style="Hint.TLabel").pack()
        ttk.Button(card, text="关闭", command=win.destroy).pack(pady=(10, 0))

        self._center_window(win)
        win.grab_set()

    def _on_organize_change(self):
        show = self.organize_var.get() == "自定义模板"
        if show == getattr(self, "template_row_visible", None):
            return
        if show:
            self.template_label.grid()
            self.template_entry.grid()
            self.template_hint.grid()
        else:
            self.template_label.grid_remove()
            self.template_entry.grid_remove()
            self.template_hint.grid_remove()
        self.template_row_visible = show

    def toggle_advanced(self):
        if self.advanced_visible:
            self.advanced_frame.grid_remove()
            self.advanced_btn.config(text="高级过滤 ▾")
        else:
            self.advanced_frame.grid()
            self.advanced_btn.config(text="高级过滤 ▴")
        self.advanced_visible = not self.advanced_visible
        self.after(30, self._update_scrollbar)

    def _sort_tree(self, col):
        reverse = self._sort_reverse.get(col, False)
        key = "size_b" if col == "size" else col
        items = list(self.tree.get_children(""))
        try:
            items.sort(key=lambda i: float(self.tree.set(i, key) or 0) if key == "size_b"
                       else (self.tree.set(i, key) or "").lower(), reverse=reverse)
        except ValueError:
            items.sort(key=lambda i: (self.tree.set(i, key) or "").lower(), reverse=reverse)
        for item in items:
            self.tree.move(item, "", "end")
        self._sort_reverse[col] = not reverse

    def _show_tree_menu(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection(set((item,)))
            self.tree_menu.tk_popup(event.x_root, event.y_root)

    def _selected_path(self):
        item = self.tree.selection()
        return self.tree.set(item[0], "src") if item else ""

    def _open_selected_folder(self):
        path = self._selected_path()
        if path and os.path.exists(path):
            subprocess.Popen(["explorer", f"/select,{path}"])

    def _copy_selected_path(self):
        path = self._selected_path()
        if path:
            self.clipboard_clear()
            self.clipboard_append(path)

    def _refresh_history_buttons(self):
        self.undo_btn.config(state="normal" if any(not op["undone"] for op in self.history) else "disabled")
        self.redo_btn.config(state="normal" if any(op["undone"] for op in self.history) else "disabled")

    def _start_operation(self, name):
        self.running = True
        self.operation = name
        self.cancel_event = threading.Event()
        self.scan_btn.config(state="disabled")
        self.dry_btn.config(state="disabled")
        self.move_btn.config(state="disabled")
        self.undo_btn.config(state="disabled")
        self.redo_btn.config(state="disabled")
        self.cancel_btn.config(state="normal")
        self.progress.config(mode="determinate", value=0)

    def _finish_operation(self, message=""):
        self.running = False
        self.operation = ""
        self.scan_btn.config(state="normal")
        self.dry_btn.config(state="normal")
        self.cancel_btn.config(state="disabled")
        self._refresh_history_buttons()
        if message:
            self.count_var_label.config(text=message)

    def cancel(self):
        if self.running:
            self.cancel_event.set()
            self._log_line("已请求取消，正在等待当前步骤结束…")

    def _validate(self):
        dirs = [d for d in self._source_dirs() if os.path.isdir(d)]
        if not dirs:
            messagebox.showwarning(APP_TITLE, "请至少添加一个有效的来源目录。")
            return None
        out = self.out_var.get().strip()
        if not out:
            messagebox.showwarning(APP_TITLE, "请选择输出目录。")
            return None
        exts = parse_extensions(self.ext_var.get())
        if not exts:
            messagebox.showwarning(APP_TITLE, "请填写至少一个文件后缀。")
            return None
        try:
            unit = self.size_unit_var.get()
            min_bytes = parse_size(self.min_size_var.get(), unit)
            max_bytes = parse_size(self.max_size_var.get(), unit)
            mtime_from = parse_date(self.mtime_from_var.get())
            mtime_to = parse_date(self.mtime_to_var.get(), end=True)
        except ValueError as exc:
            messagebox.showwarning(APP_TITLE, str(exc))
            return None
        if min_bytes is not None and max_bytes is not None and min_bytes > max_bytes:
            messagebox.showwarning(APP_TITLE, "最小大小不能大于最大大小。")
            return None
        if mtime_from is not None and mtime_to is not None and mtime_from > mtime_to:
            messagebox.showwarning(APP_TITLE, "开始日期不能晚于结束日期。")
            return None
        pattern_text = self.name_filter_var.get().strip()
        pattern = None
        use_regex = bool(self.use_regex_var.get())
        if pattern_text and use_regex:
            try:
                pattern = re.compile(pattern_text)
            except re.error as exc:
                messagebox.showwarning(APP_TITLE, f"正则表达式无效：{exc}")
                return None
        elif pattern_text:
            pattern = pattern_text
        return {
            "src_dirs": dirs, "out": out, "exts": exts, "min_bytes": min_bytes,
            "max_bytes": max_bytes, "mtime_from": mtime_from, "mtime_to": mtime_to,
            "pattern": pattern, "use_regex": use_regex,
            "exclude_dirs": parse_tokens(self.exclude_dirs_var.get()),
            "include_hidden": bool(self.include_hidden_var.get()),
            "include_empty": bool(self.include_empty_var.get()),
            "dedupe": bool(self.dedupe_var.get()),
            "copy_mode": bool(self.copy_mode_var.get()),
            "mode": self.mode_var.get(), "organize": self.organize_var.get(),
            "organize_template": self.template_var.get().strip() or DEFAULT_TEMPLATE,
            "recursive": bool(self.recursive_var.get()),
            "theme": self.theme,
        }

    def scan(self, dry=False):
        if self.running:
            return
        self._save_current_profile(quiet=True)
        cfg = self._validate()
        if not cfg:
            return
        self.last_cfg = cfg
        out = cfg["out"]
        if not os.path.isdir(out):
            try:
                os.makedirs(out, exist_ok=True)
                self._log_line(f"已创建输出目录：{out}")
            except OSError as exc:
                messagebox.showerror(APP_TITLE, f"无法创建输出目录：{exc}")
                return
        for root in cfg["src_dirs"]:
            if is_subpath(out, root):
                self._log_line("提示：输出目录位于来源目录内，扫描时已自动跳过输出目录。")
                break
        if cfg["copy_mode"]:
            self._log_line("提示：当前为复制模式，原文件会保留。")
        self._start_operation("scan")
        self.count_var_label.config(text="扫描中…")
        self.progress.config(mode="indeterminate")
        self.progress.start(12)
        self.dry_run = dry
        thread = threading.Thread(target=self._scan_worker, args=(cfg,), daemon=True)
        thread.start()

    def _scan_worker(self, cfg):
        try:
            files = scan_files(
                cfg["src_dirs"], cfg["exts"], cfg["recursive"], cfg["out"],
                cfg["min_bytes"], cfg["max_bytes"], cfg["exclude_dirs"],
                cfg["pattern"], cfg["use_regex"], cfg["mtime_from"], cfg["mtime_to"],
                cfg["include_hidden"], cfg["include_empty"], self.cancel_event)
            duplicate_count = 0
            if cfg["dedupe"]:
                files, duplicate_count = dedupe_files(files, self.cancel_event)
            self.msg_queue.put(("log", f"扫描到 {len(files)} 个文件"
                                       + (f"，跳过重复 {duplicate_count} 个" if duplicate_count else "") + "。"
                                       + ("（已取消，仅显示已找到的部分）" if self.cancel_event.is_set() else "")))
            plan = plan_targets(files, cfg["out"], cfg["mode"], cfg["organize"], cfg.get("organize_template"))
            movable = [p for p in plan if p[1]]
            total = 0
            for src, _, _ in movable:
                try:
                    total += os.path.getsize(src)
                except OSError:
                    pass
            stats = {"skip": len(plan) - len(movable), "total": total, "dupe": duplicate_count}
            self.msg_queue.put(("done_scan", (plan, stats)))
        except Exception as exc:
            self.msg_queue.put(("log", f"扫描失败：{exc}"))
            self.msg_queue.put(("done_scan", ([], {})))

    def _finish_scan(self, payload):
        plan, stats = payload
        self.plan = plan
        self.plan_stats = stats
        self.tree.delete(*self.tree.get_children())
        self.insert_token += 1
        token = self.insert_token
        self.move_btn.config(state="disabled")
        self.count_var_label.config(text="正在加载预览…")
        self.progress.stop()
        self.progress.config(mode="determinate", value=100)

        rows = []
        for src, dest, rel in plan:
            try:
                size = os.path.getsize(src)
            except OSError:
                size = 0
            display = os.path.basename(dest) if dest else "跳过（同名或在输出目录内）"
            rows.append((src, rel, human_size(size), display, size))
        self.pending_rows = rows
        self.pending_index = 0
        self._insert_batch(token)

    def _insert_batch(self, token):
        if token != self.insert_token:
            return
        rows = getattr(self, "pending_rows", [])
        end = min(self.pending_index + 200, len(rows))
        for offset, row in enumerate(rows[self.pending_index:end]):
            tags = ("oddrow",) if (self.pending_index + offset) % 2 else ()
            self.tree.insert("", "end", values=row, tags=tags)
        self.pending_index = end
        if end < len(rows):
            self.after(5, lambda: self._insert_batch(token))
            return
        movable = sum(1 for p in self.plan if p[1])
        total = self.plan_stats.get("total", 0)
        skip = self.plan_stats.get("skip", 0)
        dupe = self.plan_stats.get("dupe", 0)
        text = f"可处理 {movable} 个 · 共 {human_size(total)}"
        if skip:
            text += f" · 跳过 {skip}"
        if dupe:
            text += f" · 去重 {dupe}"
        self.count_var_label.config(text=text)
        self.move_btn.config(state="normal" if movable else "disabled")
        self._finish_operation(text)
        if getattr(self, "dry_run", False):
            messagebox.showinfo(APP_TITLE, f"预览完成：{text}\n\n未执行任何文件操作。")

    def _preflight(self, targets, cfg):
        issues = []
        mode_key = {"自动加序号（推荐）": "suffix", "跳过同名": "skip", "覆盖同名": "overwrite"}[cfg["mode"]]
        existing = [(s, d) for s, d in targets if os.path.exists(d)]
        if mode_key == "overwrite" and existing:
            names = "、".join(os.path.basename(d) for _, d in existing[:5])
            issues.append(f"将覆盖 {len(existing)} 个已存在文件，例如：{names}")
        total = 0
        for src, _ in targets:
            try:
                total += os.path.getsize(src)
            except OSError:
                pass
        try:
            free = shutil.disk_usage(cfg["out"]).free
            if total > free:
                issues.append(f"输出盘可用空间 {human_size(free)}，小于待处理 {human_size(total)}")
        except OSError:
            pass
        readonly = [s for s, _ in targets if not os.access(s, os.W_OK)]
        if readonly:
            issues.append(f"有 {len(readonly)} 个来源文件可能只读或无写权限")
        long_paths = [d for _, d in targets if len(os.path.abspath(d)) > 260]
        if long_paths:
            issues.append(f"有 {len(long_paths)} 个目标路径超过 260 字符，可能失败")
        return issues

    def move(self):
        if self.running or not self.plan:
            return
        targets = [(s, d) for s, d, _ in self.plan if d]
        if not targets:
            return
        cfg = self.last_cfg or self._validate()
        if not cfg:
            return
        issues = self._preflight(targets, cfg)
        msg = f"即将处理 {len(targets)} 个文件，"
        msg += "复制" if cfg["copy_mode"] else "移动"
        msg += f"到：{cfg['out']}\n\n"
        if issues:
            msg += "注意事项：\n• " + "\n• ".join(issues[:8]) + "\n\n"
        msg += "确定继续吗？"
        if not messagebox.askyesno(APP_TITLE, msg):
            return
        if not os.path.isdir(cfg["out"]):
            messagebox.showwarning(APP_TITLE, "输出目录不存在，请重新扫描。")
            return
        self._save_current_profile(quiet=True)
        self._start_operation("move")
        self.count_var_label.config(text="处理中…")
        threading.Thread(target=self._move_worker, args=(targets, cfg["copy_mode"]), daemon=True).start()

    def _move_worker(self, targets, copy_mode):
        done, failed = [], []
        sizes = []
        for src, _ in targets:
            try:
                sizes.append(os.path.getsize(src))
            except OSError:
                sizes.append(0)
        total_bytes = sum(sizes) or 1
        processed = 0
        for (src, dest), size in zip(targets, sizes):
            if self.cancel_event.is_set():
                break
            try:
                os.makedirs(os.path.dirname(dest), exist_ok=True)
                if copy_mode:
                    shutil.copy2(src, dest)
                else:
                    shutil.move(src, dest)
                done.append([src, dest, size])
            except Exception as exc:
                failed.append([src, dest, str(exc)])
            processed += size
            self.msg_queue.put(("progress", min(100, processed * 100 / total_bytes)))
        cancelled = self.cancel_event.is_set()
        self.msg_queue.put(("log", f"处理完成：成功 {len(done)} 个，失败 {len(failed)} 个"
                                   + ("（已取消）" if cancelled else "") + "。"))
        self.msg_queue.put(("done_move", (done, failed, cancelled)))

    def _finish_move(self, result):
        done, failed, cancelled = result
        csv_path = ""
        if failed:
            csv_path = write_failure_csv(failed)
            self._log_line(f"失败清单已导出：{csv_path}" if csv_path else "失败清单导出失败。")
        copy_mode = bool((self.last_cfg or {}).get("copy_mode", False))
        if done:
            op = {
                "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "moves": [[item[0], item[1]] for item in done],
                "copy_mode": copy_mode,
                "undone": False,
            }
            self.history.append(op)
            self.history = self.history[-10:]
            save_history(self.history)
            self._log_line("可通过「撤销」还原本次操作。")
        self.plan = []
        self.tree.delete(*self.tree.get_children())
        self.move_btn.config(state="disabled")
        self._finish_operation("处理完成，列表已清空")

        title = "已取消" if cancelled else ("复制完成" if copy_mode else "整理完成")
        lines = [f"成功 {len(done)} 个，失败 {len(failed)} 个。"]
        if csv_path:
            lines.append(f"失败清单：{csv_path}")
        if done:
            lines.append("可通过「撤销」还原本次操作。")
        if not done and not failed:
            lines = ["没有处理任何文件。"]
        messagebox.showinfo(title, "\n".join(lines), parent=self)

    def undo(self):
        self._history_action("undo")

    def redo(self):
        self._history_action("redo")

    def _history_action(self, action):
        if self.running:
            return
        candidates = [i for i, op in enumerate(self.history) if op["undone"] == (action == "redo")]
        if not candidates:
            return
        index = candidates[-1]
        op = self.history[index]
        label = "撤销" if action == "undo" else "重做"
        if not messagebox.askyesno(APP_TITLE, f"确定{label} {len(op['moves'])} 个文件的操作？"):
            return
        self._start_operation(label)
        self.count_var_label.config(text=f"{label}中…")
        threading.Thread(target=self._history_worker, args=(action, index, op), daemon=True).start()

    def _history_worker(self, action, index, op):
        done, failed = [], []
        applied, remaining = [], []
        moves = op["moves"]
        ordered = list(reversed(moves)) if action == "undo" else list(moves)
        total = len(ordered) or 1
        cancelled = False

        for i, (src, dst) in enumerate(ordered, 1):
            if self.cancel_event.is_set():
                cancelled = True
                remaining.extend(ordered[i - 1:])
                break
            try:
                if action == "undo" and op["copy_mode"]:
                    if os.path.exists(dst):
                        os.remove(dst)
                    done.append([dst, "已删除副本"])
                    remaining.append([src, dst])
                elif action == "undo":
                    if not os.path.exists(dst):
                        raise FileNotFoundError("目标文件已不存在")
                    parent = os.path.dirname(src)
                    os.makedirs(parent, exist_ok=True)
                    target = src
                    base, ext = os.path.splitext(os.path.basename(src))
                    suffix = 1
                    while os.path.exists(target):
                        target = os.path.join(parent, f"{base}_恢复{suffix}{ext}")
                        suffix += 1
                    shutil.move(dst, target)
                    done.append([target, "已还原"])
                    applied.append([target, dst])
                else:
                    if not os.path.exists(src):
                        raise FileNotFoundError("来源文件已不存在")
                    os.makedirs(os.path.dirname(dst), exist_ok=True)
                    if op["copy_mode"]:
                        shutil.copy2(src, dst)
                    else:
                        shutil.move(src, dst)
                    done.append([src, dst])
                    remaining.append([src, dst])
            except Exception as exc:
                failed.append([src, dst, str(exc)])
                remaining.append([src, dst])
            self.msg_queue.put(("progress", i * 100 / total))

        complete = not cancelled and not failed
        if action == "undo" and not op["copy_mode"]:
            keep = list(reversed(applied)) if not remaining else list(reversed(remaining))
            new_undone = bool(not remaining)
        elif action == "undo":
            keep = moves if complete else list(reversed(remaining))
            new_undone = complete
        else:
            keep = moves
            new_undone = not complete

        self.msg_queue.put(("log", f"{'撤销' if action == 'undo' else '重做'}完成：成功 {len(done)} 个，失败 {len(failed)} 个"
                                   + ("（已取消）" if cancelled else "") + "。"))
        self.msg_queue.put(("done_history", (action, index, keep, new_undone, done, failed, cancelled)))

    def _finish_history(self, payload):
        action, index, keep, new_undone, done, failed, cancelled = payload
        csv_path = ""
        if failed:
            csv_path = write_failure_csv(failed)
            self._log_line(f"失败清单已导出：{csv_path}" if csv_path else "失败清单导出失败。")
        if index < len(self.history):
            self.history[index]["moves"] = keep
            self.history[index]["undone"] = new_undone
            save_history(self.history)
        label = "撤销" if action == "undo" else "重做"
        self._finish_operation(f"{label}完成")

        title = f"{label}已取消" if cancelled else f"{label}完成"
        lines = [f"成功 {len(done)} 个，失败 {len(failed)} 个。"]
        if csv_path:
            lines.append(f"失败清单：{csv_path}")
        if not done and not failed:
            lines = ["没有处理任何文件。"]
        messagebox.showinfo(title, "\n".join(lines), parent=self)

    def open_output(self):
        path = self.out_var.get().strip()
        if path and os.path.isdir(path):
            os.startfile(path)
        else:
            messagebox.showwarning(APP_TITLE, "输出目录不存在。")

    def _drain_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self._log_line(payload)
                elif kind == "progress":
                    self.progress.config(value=payload)
                elif kind == "done_scan":
                    self._finish_scan(payload)
                elif kind == "done_move":
                    self._finish_move(payload)
                elif kind == "done_history":
                    self._finish_history(payload)
        except queue.Empty:
            pass
        self.after(80, self._drain_queue)

    def _on_close(self):
        self._save_current_profile(quiet=True)
        try:
            self._dnd_uninstall()
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
