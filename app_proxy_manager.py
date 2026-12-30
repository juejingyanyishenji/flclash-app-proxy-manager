"""FlClash 分应用代理可视化管理工具 (Windows).

特性:
- 纯 Win32/COM 快速扫描本机应用（开始菜单、桌面快捷方式、注册表、运行中进程、当前联网进程）
- 提取真实应用图标，提供深色/浅色主题与双栏可视化管理界面
- 自动检测 FlClash 运行环境（配置文件接入、TUN 模式、系统代理、9090 热更新接口）
- 支持查看同目录子进程 .exe、右键菜单、快捷键与一键热更新生效
"""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import gc
import json
import os
import queue
import re
import subprocess
import sys
import tempfile
import threading
import time
from datetime import datetime
import tkinter as tk
from dataclasses import dataclass, field
from pathlib import Path
from tkinter import filedialog, font as tkfont, messagebox, ttk
import urllib.error
import urllib.request
import winreg

from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps, ImageTk
import pythoncom
import win32api
import win32com.client
import win32con
import win32gui
import win32ui

APP_VERSION = "v1.1.2"
BASE_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
RULES_FILE = BASE_DIR / "proxy-apps.yaml"
PER_APP_CONFIG_FILE = BASE_DIR / "flclash-per-app.yaml"
LEGACY_PER_APP_CONFIG_FILE = BASE_DIR / "flclash-hy2-per-app.yaml"
SETTINGS_FILE = BASE_DIR / "app_proxy_settings.json"
BACKUPS_DIR = BASE_DIR / "backups"
DEFAULT_API_URL = "http://127.0.0.1:9090"
PROVIDER_NAME = "proxy-apps"

# FlClash 默认数据目录（仅只读检测状态，不直接改写 FlClash 内部存储）
FLCLASH_DATA_DIR = Path(os.environ.get("APPDATA", "")) / "com.follow" / "clash"

# 代理客户端自身进程（禁止写入 Proxy 白名单，避免自身流量绕回隧道产生死循环）
PROXY_SELF_EXES = {
    "flclash.exe",
    "flclashcore.exe",
    "flclashhelperservice.exe",
    "mihomo.exe",
    "clash.exe",
    "clash-verge.exe",
    "verge.exe",
}


def resolve_per_app_config_file(custom_path: str = "") -> Path:
    """解析主配置文件路径：若用户手动指定 main_config_path 则优先使用，否则沿用 v1.0.0 默认解析。"""
    raw = (custom_path or "").strip()
    if raw:
        p = Path(raw)
        if not p.is_absolute():
            p = BASE_DIR / p
        return p
    if PER_APP_CONFIG_FILE.exists() or not LEGACY_PER_APP_CONFIG_FILE.exists():
        return PER_APP_CONFIG_FILE
    return LEGACY_PER_APP_CONFIG_FILE


def _norm_path_key(raw: str) -> str:
    s = (raw or "").strip()
    if not s:
        return ""
    try:
        return str(Path(s).resolve()).lower()
    except Exception:
        return s.lower()


def discover_local_config_candidates(
    extra_history: list[str] | None = None,
    hidden_paths: list[str] | None = None,
    *,
    include_hidden: bool = False,
) -> list[str]:
    """发现程序目录及历史记录中可供选择的本地 YAML 主配置文件（排除 proxy-apps.yaml、示例与备份文件）。"""
    hidden_keys = set() if include_hidden else {_norm_path_key(x) for x in (hidden_paths or []) if x}
    seen_keys: set[str] = set()
    candidates: list[str] = []

    def _try_add(raw_path: str) -> None:
        s = (raw_path or "").strip()
        if not s:
            return
        k = _norm_path_key(s)
        if not k or k in seen_keys or k in hidden_keys:
            return
        seen_keys.add(k)
        candidates.append(s)

    for p in (extra_history or []):
        _try_add(p)

    if BASE_DIR.is_dir():
        for p in sorted(BASE_DIR.glob("*.yaml"), key=lambda x: x.name.lower()):
            low = p.name.lower()
            if (
                low == RULES_FILE.name.lower()
                or low.endswith(".example.yaml")
                or ".appproxy.bak-" in low
                or ".bak-" in low
            ):
                continue
            _try_add(str(p))
    return candidates


def auto_detect_matching_config(
    api_url: str = DEFAULT_API_URL,
    secret: str = "",
    extra_paths: list[str] | None = None,
) -> tuple[Path | None, str]:
    """根据当前 FlClash 实时 /proxies 结构，在本地与历史 YAML 中自动识别匹配的主配置文件。"""
    code, data, err = _api_request(api_url, "/proxies", secret=secret, timeout=2.5)
    if code != 200 or not isinstance(data, dict) or not isinstance(data.get("proxies"), dict):
        detail = (
            "需要 Secret 鉴权"
            if code == 401
            else (err or (f"HTTP {code}" if code else "无法连接 API 或超时"))
        )
        return None, f"无法连接 FlClash API（{detail}）"

    # 收集所有待检测目录：程序目录 + 历史/当前路径所在目录
    scan_paths: list[Path] = []
    seen_keys: set[str] = set()

    def _add_file(p: Path) -> None:
        if not p.is_file():
            return
        low = p.name.lower()
        if (
            low == RULES_FILE.name.lower()
            or low.endswith(".example.yaml")
            or ".appproxy.bak-" in low
            or ".bak-" in low
        ):
            return
        k = _norm_path_key(str(p))
        if k not in seen_keys:
            seen_keys.add(k)
            scan_paths.append(p)

    search_dirs: list[Path] = [BASE_DIR]
    for raw in (extra_paths or []):
        s = (raw or "").strip()
        if not s:
            continue
        p = Path(s)
        _add_file(p)
        if p.parent.is_dir() and p.parent not in search_dirs:
            search_dirs.append(p.parent)

    for d in search_dirs:
        if not d.is_dir():
            continue
        for p in sorted(d.glob("*.yaml"), key=lambda x: x.name.lower()):
            _add_file(p)

    # 先解析实时签名
    live_map: dict = data["proxies"]
    live_groups: set[str] = set()
    live_nodes: set[str] = set()
    live_provider_nodes: set[str] = set()
    live_dialer: dict[str, str] = {}
    live_proxy_members: list[str] = []
    for name, obj in live_map.items():
        if name in BUILTIN_PROXY_NAMES or not isinstance(obj, dict):
            continue
        ptype = str(obj.get("type") or "")
        if isinstance(obj.get("all"), list) or ptype in PROXY_GROUP_TYPES:
            live_groups.add(name)
            if name == "Proxy":
                live_proxy_members = [str(x) for x in (obj.get("all") or [])]
        else:
            live_nodes.add(name)
            if str(obj.get("provider-name") or "").strip():
                live_provider_nodes.add(name)
            dp = str(obj.get("dialer-proxy") or "").strip()
            if dp:
                live_dialer[name] = dp

    if not live_groups and not live_nodes:
        return None, "FlClash 实时 /proxies 未返回有效代理组或节点"

    matches: list[tuple[bool, float, Path]] = []
    for p in scan_paths:
        try:
            text = p.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            continue
        target = extract_yaml_proxy_signature(text)
        if not target["group_names"] and not target["proxy_names"]:
            continue
        comp_nodes = (live_nodes - live_provider_nodes) if target["has_proxy_providers"] else live_nodes
        comp_dialer = (
            {k: v for k, v in live_dialer.items() if k not in live_provider_nodes}
            if target["has_proxy_providers"]
            else live_dialer
        )
        if target["group_names"] != live_groups:
            continue
        if target["proxy_names"] != comp_nodes:
            continue
        if target["proxy_group_uses_provider"]:
            if any(m not in live_proxy_members for m in target["proxy_group_members"]):
                continue
        elif target["proxy_group_members"] != live_proxy_members:
            continue
        if target["dialer_proxies"] != comp_dialer:
            continue
        has_marker = _find_marker_pair(text) is not None
        try:
            mtime = p.stat().st_mtime
        except OSError:
            mtime = 0.0
        matches.append((has_marker, mtime, p))

    if not matches:
        return None, "未找到与当前 FlClash 运行结构一致的本地配置文件（可点「浏览...」手动选择）"

    matches.sort(key=lambda item: (1 if item[0] else 0, item[1]), reverse=True)
    best_has_marker, _, best_path = matches[0]
    suffix = "" if best_has_marker else "（提醒：该文件缺少规则段标记）"
    if len(matches) > 1:
        return best_path, f"已自动识别：{best_path.name}（共匹配 {len(matches)} 份，已选最新）{suffix}"
    return best_path, f"已自动识别：{best_path.name}{suffix}"


def bind_text_context_menu(widget: tk.Widget, get_palette: callable) -> None:
    """为 tk.Entry 绑定无叠影的自定义深浅色右键编辑菜单（剪切/复制/粘贴/全选/清空）与 Ctrl+A 全选。"""

    def _select_all(_event: tk.Event | None = None) -> str:
        try:
            widget.focus_set()
            widget.select_range(0, tk.END)
            widget.icursor(tk.END)
        except Exception:
            pass
        return "break"

    def _popup(event: tk.Event) -> str:
        p = get_palette()
        try:
            has_sel = bool(widget.selection_present())
        except Exception:
            has_sel = False
        try:
            has_text = bool(widget.get())
        except Exception:
            has_text = False
        try:
            has_clip = bool(widget.clipboard_get())
        except Exception:
            has_clip = False

        widget.focus_set()

        # 关闭同窗口内上一次打开的自定义右键菜单
        top = widget.winfo_toplevel()
        old_menu = getattr(top, "_custom_text_menu", None)
        if old_menu is not None:
            try:
                old_menu.destroy()
            except Exception:
                pass

        menu = tk.Toplevel(top)
        top._custom_text_menu = menu
        menu.overrideredirect(True)
        menu.attributes("-topmost", True)
        menu.configure(bg=p["border"])

        box = tk.Frame(menu, bg=p["surface"], padx=4, pady=4)
        box.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)

        def _close(_e: tk.Event | None = None) -> None:
            try:
                menu.destroy()
            except Exception:
                pass
            if getattr(top, "_custom_text_menu", None) is menu:
                top._custom_text_menu = None

        def _run(action: callable) -> None:
            _close()
            try:
                widget.focus_set()
                action()
            except Exception:
                pass

        items: list[tuple[str, str, bool, callable] | None] = [
            ("剪切", "Ctrl+X", has_sel, lambda: widget.event_generate("<<Cut>>")),
            ("复制", "Ctrl+C", has_sel, lambda: widget.event_generate("<<Copy>>")),
            ("粘贴", "Ctrl+V", has_clip, lambda: widget.event_generate("<<Paste>>")),
            None,
            ("全选", "Ctrl+A", has_text, _select_all),
            ("清空", "", has_text, lambda: widget.delete(0, tk.END)),
        ]

        for spec in items:
            if spec is None:
                tk.Frame(box, bg=p["border"], height=1).pack(fill=tk.X, padx=6, pady=4)
                continue
            label_txt, shortcut_txt, enabled, cb = spec
            row = tk.Frame(box, bg=p["surface"], padx=10, pady=5, cursor="hand2" if enabled else "arrow")
            row.pack(fill=tk.X)
            fg_main = p["text"] if enabled else p["muted"]
            lbl = tk.Label(
                row,
                text=label_txt,
                font=("Microsoft YaHei UI", 9),
                fg=fg_main,
                bg=p["surface"],
                anchor="w",
                width=6,
            )
            lbl.pack(side=tk.LEFT)
            sc = tk.Label(
                row,
                text=shortcut_txt,
                font=("Consolas", 8),
                fg=p["muted"],
                bg=p["surface"],
                anchor="e",
                width=7,
            )
            sc.pack(side=tk.RIGHT, padx=(10, 0))
            if enabled:
                def _enter(_e: tk.Event, r=row, l=lbl, s=sc) -> None:
                    r.configure(bg=p["accent"])
                    l.configure(bg=p["accent"], fg="#FFFFFF")
                    s.configure(bg=p["accent"], fg="#E2E8F0")

                def _leave(_e: tk.Event, r=row, l=lbl, s=sc) -> None:
                    r.configure(bg=p["surface"])
                    l.configure(bg=p["surface"], fg=p["text"])
                    s.configure(bg=p["surface"], fg=p["muted"])

                for w in (row, lbl, sc):
                    w.bind("<Enter>", _enter)
                    w.bind("<Leave>", _leave)
                    w.bind("<ButtonRelease-1>", lambda _e, fn=cb: _run(fn))

        menu.update_idletasks()
        menu.geometry(f"+{event.x_root}+{event.y_root}")
        menu.bind("<Escape>", _close)
        menu.bind("<FocusOut>", _close)
        menu.focus_force()
        top.bind("<Button-1>", lambda e: _close() if e.widget is not menu else None, add="+")
        return "break"

    widget.bind("<Button-3>", _popup, add="+")
    widget.bind("<Control-a>", _select_all, add="+")
    widget.bind("<Control-A>", _select_all, add="+")

# 常见 Windows 系统底层噪声进程，默认过滤以保持列表清爽
SYSTEM_NOISE_EXES = {
    "system",
    "idle",
    "registry",
    "smss.exe",
    "csrss.exe",
    "wininit.exe",
    "services.exe",
    "lsass.exe",
    "svchost.exe",
    "fontdrvhost.exe",
    "winlogon.exe",
    "dwm.exe",
    "conhost.exe",
    "sihost.exe",
    "taskhostw.exe",
    "ctfmon.exe",
    "runtimebroker.exe",
    "searchindexer.exe",
    "searchhost.exe",
    "startmenuexperiencehost.exe",
    "shellexperiencehost.exe",
    "textinputhost.exe",
    "dllhost.exe",
    "audiodg.exe",
    "spoolsv.exe",
    "wudfhost.exe",
    "dashost.exe",
    "memory compression",
    "vmmem",
    "unins000.exe",
    "uninstall.exe",
    "setup.exe",
    "updater.exe",
    "backgroundtaskhost.exe",
    "applicationframehost.exe",
    "systemsettings.exe",
    "securityhealthservice.exe",
    "securityhealthsystray.exe",
    "msedgewebview2.exe",
    "widgetservice.exe",
    "widgets.exe",
    "smartscreen.exe",
}

UNINSTALL_KEYWORDS = ("uninstall", "unins", "卸载", "帮助", "help", "readme", "repair")

THEMES = {
    "dark": {
        "bg": "#0E1117",
        "surface": "#161B22",
        "surface_alt": "#1C222D",
        "surface_hover": "#232A38",
        "surface_active": "#2A3344",
        "input_bg": "#11161F",
        "border": "#283140",
        "ghost_border": "#222A37",
        "border_focus": "#4F8CFF",
        "accent": "#4F8CFF",
        "accent_hover": "#669CFF",
        "accent_pressed": "#3B77E8",
        "accent_text": "#FFFFFF",
        "checked_row": "#152033",
        "checked_hover": "#1B2A42",
        "text": "#F0F4FA",
        "text_secondary": "#A6B1C2",
        "muted": "#6E7B8F",
        "success": "#34D399",
        "success_bg": "#122B24",
        "info": "#60A5FA",
        "info_bg": "#14233B",
        "neutral": "#94A3B8",
        "neutral_bg": "#1E2530",
        "warning": "#FBBF24",
        "warning_bg": "#2E2312",
        "danger": "#F87171",
        "danger_bg": "#33181C",
        "pill_bg": "#1F2633",
        "pill_active_bg": "#4F8CFF",
        "pill_active_fg": "#FFFFFF",
        "badge_bg": "#283244",
        "badge_active_bg": "#336CE0",
        "scroll_bg": "#161B22",
        "scroll_thumb": "#435066",
        "scroll_hover": "#5E708F",
    },
    "light": {
        "bg": "#F1F5F9",
        "surface": "#FFFFFF",
        "surface_alt": "#F8FAFC",
        "surface_hover": "#EEF2F7",
        "surface_active": "#E2E8F0",
        "input_bg": "#F8FAFC",
        "border": "#E2E8F0",
        "ghost_border": "#E8EEF5",
        "border_focus": "#2563EB",
        "accent": "#2563EB",
        "accent_hover": "#1D4ED8",
        "accent_pressed": "#1E40AF",
        "accent_text": "#FFFFFF",
        "checked_row": "#EFF6FF",
        "checked_hover": "#E2EEFF",
        "text": "#0F172A",
        "text_secondary": "#475569",
        "muted": "#64748B",
        "success": "#15803D",
        "success_bg": "#DCFCE7",
        "info": "#1D4ED8",
        "info_bg": "#DBEAFE",
        "neutral": "#475569",
        "neutral_bg": "#F1F5F9",
        "warning": "#B45309",
        "warning_bg": "#FEF3C7",
        "danger": "#DC2626",
        "danger_bg": "#FEE2E2",
        "pill_bg": "#E9EEF6",
        "pill_active_bg": "#2563EB",
        "pill_active_fg": "#FFFFFF",
        "badge_bg": "#DCE4F0",
        "badge_active_bg": "#1D4ED8",
        "scroll_bg": "#FFFFFF",
        "scroll_thumb": "#CBD5E1",
        "scroll_hover": "#94A3B8",
    },
}


@dataclass
class AppEntry:
    exe: str
    display_name: str
    exe_path: str = ""
    running: bool = False
    net_active: bool = False
    sources: set[str] = field(default_factory=set)

    @property
    def key(self) -> str:
        return self.exe.lower()


@dataclass
class FlClashEnvStatus:
    flclash_installed: bool = False
    flclash_running: bool = False
    per_app_profile_active: bool | None = None
    proxy_all_active: bool = False
    tun_enabled: bool | None = None
    system_proxy_enabled: bool | None = None
    mode: str = ""
    detected_controller: str = ""
    api_online: bool = False
    api_version: str = ""
    api_error: str = ""
    live_net_processes: dict[str, tuple[str, str]] = field(default_factory=dict)  # lower_exe -> (exe, path)


APP_USER_MODEL_ID = "FlClash.AppProxyManager.Desktop"


def resolve_app_ico_path() -> Path | None:
    """定位打包内 (sys._MEIPASS) 或程序同目录下的现有 app_icon.ico。"""
    candidates: list[Path] = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "app_icon.ico")
    candidates.append(BASE_DIR / "app_icon.ico")
    for p in candidates:
        if p.is_file():
            return p
    return None


def set_app_user_model_id() -> None:
    """设置固定 AppUserModelID，确保任务栏独立分组并使用本程序图标而非 Python 图标。"""
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
    except Exception:
        pass


def enable_dpi_awareness() -> float:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    try:
        dpi = ctypes.windll.user32.GetDpiForSystem()
        return max(1.0, dpi / 96.0)
    except Exception:
        return 1.0


def apply_dwm_dark_titlebar(window: tk.Misc, dark: bool) -> None:
    """设置 Windows 10/11 原生标题栏深色/浅色模式。"""
    try:
        window.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
        if not hwnd:
            hwnd = window.winfo_id()
        val = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):
            res = ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attr, ctypes.byref(val), ctypes.sizeof(val)
            )
            if res == 0:
                break
    except Exception:
        pass


def load_ui_settings() -> dict:
    defaults = {
        "theme": "dark",
        "api_url": DEFAULT_API_URL,
        "secret": "",
        "default_proxy_node": "",
        "main_config_path": "",
        "config_history": [],
        "hidden_config_paths": [],
        "auto_apply": False,
        "hide_on_minimize": False,
        "geometry": "1120x700",
        "api_geometry": "560x580",
    }
    if not SETTINGS_FILE.exists():
        return defaults
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            defaults.update({k: v for k, v in data.items() if k in defaults})
    except Exception:
        pass
    if not isinstance(defaults.get("config_history"), list):
        defaults["config_history"] = []
    if not isinstance(defaults.get("hidden_config_paths"), list):
        defaults["hidden_config_paths"] = []
    return defaults


def save_ui_settings(settings: dict) -> None:
    try:
        SETTINGS_FILE.write_text(
            json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except Exception:
        pass


def load_selected_rules(path: Path, custom_config_path: str = "") -> list[str]:
    """读取 proxy-apps.yaml 中已保存的 PROCESS-NAME 列表（若缺失则从主配置回退读取）。"""
    fallback_cfg = resolve_per_app_config_file(custom_config_path)
    target = path if path.exists() else fallback_cfg
    if not target.exists():
        return []
    exes: list[str] = []
    seen: set[str] = set()
    for raw_line in target.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = raw_line.strip()
        if line.startswith("-"):
            line = line[1:].strip()
        if line.upper().startswith("PROCESS-NAME,"):
            parts = line.split(",", 2)
            if len(parts) >= 2 and parts[1].strip():
                if len(parts) >= 3 and parts[2].strip().upper() == "DIRECT":
                    continue
                exe = parts[1].strip()
                low = exe.lower()
                if low not in PROXY_SELF_EXES and low not in seen:
                    seen.add(low)
                    exes.append(exe)
    return exes


def save_selected_rules(path: Path, exes: list[str]) -> None:
    """将勾选的进程名写入 proxy-apps.yaml（用于保存列表记录）。"""
    clean_exes = [e for e in exes if e.lower() not in PROXY_SELF_EXES]
    sorted_exes = sorted(set(clean_exes), key=str.lower)
    if not sorted_exes:
        content = "payload: []\n"
    else:
        lines = ["payload:"] + [f"  - PROCESS-NAME,{exe}" for exe in sorted_exes]
        content = "\n".join(lines) + "\n"
    path.write_text(content, encoding="utf-8")


APP_PROXY_MARKER = "# 分应用代理配置"
APP_PROXY_LEGACY_MARKER = "# 应急配置 (分应用代理版)"
APP_PROXY_START = "# --- APP_PROXY_START ---"
APP_PROXY_END = "# --- APP_PROXY_END ---"
NATIVE_APP_PROXY_START = "# --- NATIVE_APP_PROXY_START ---"
NATIVE_APP_PROXY_END = "# --- NATIVE_APP_PROXY_END ---"
APP_PROXY_MARKER_PAIRS = (
    (APP_PROXY_START, APP_PROXY_END),
    (NATIVE_APP_PROXY_START, NATIVE_APP_PROXY_END),
)
BACKUP_KEEP_COUNT = 5
BUILTIN_PROXY_NAMES = {
    "DIRECT",
    "REJECT",
    "REJECT-DROP",
    "PASS",
    "COMPATIBLE",
    "GLOBAL",
}
PROXY_GROUP_TYPES = {"Selector", "URLTest", "Fallback", "LoadBalance", "Relay"}
APP_PROXY_FALLBACK = re.compile(
    r"""^(?P<indent>[ \t]*)-[ \t]*["']?MATCH,(?P<target>DIRECT|Proxy)["']?[ \t]*(?:\#.*)?$""",
    re.MULTILINE,
)
APP_PROXY_QUIC_RULE = "- AND,((NETWORK,UDP),(DST-PORT,443)),REJECT"


def _find_marker_pair(text: str) -> tuple[str, str] | None:
    """查找文本中成对出现的起止标记；若不成对或缺失则返回 None。"""
    for start_m, end_m in APP_PROXY_MARKER_PAIRS:
        pat = re.compile(
            rf"^[ \t]*{re.escape(start_m)}[ \t]*$.*?^[ \t]*{re.escape(end_m)}[ \t]*$",
            re.MULTILINE | re.DOTALL,
        )
        if pat.search(text):
            return start_m, end_m
    return None


def extract_marker_block_exes(config_path: Path) -> list[str] | None:
    """读取主配置文件标记段内已有的 PROCESS-NAME 进程列表；若文件不存在或无成对标记返回 None。"""
    if not config_path.is_file():
        return None
    try:
        text = config_path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return None
    pair = _find_marker_pair(text)
    if pair is None:
        return None
    start_m, end_m = pair
    pat = re.compile(
        rf"^[ \t]*{re.escape(start_m)}[ \t]*$(?P<body>.*?)^[ \t]*{re.escape(end_m)}[ \t]*$",
        re.MULTILINE | re.DOTALL,
    )
    m = pat.search(text)
    if not m:
        return None
    exes: list[str] = []
    seen: set[str] = set()
    for raw_line in m.group("body").splitlines():
        line = raw_line.strip()
        if line.startswith("-"):
            line = line[1:].strip()
        if line.upper().startswith("PROCESS-NAME,"):
            parts = line.split(",", 2)
            if len(parts) >= 2 and parts[1].strip():
                if len(parts) >= 3 and parts[2].strip().upper() == "DIRECT":
                    continue
                exe = parts[1].strip()
                low = exe.lower()
                if low not in PROXY_SELF_EXES and low not in seen:
                    seen.add(low)
                    exes.append(exe)
    return exes


def _unquote_yaml_scalar(raw: str) -> str:
    val = raw.strip()
    if not val:
        return ""
    if val[0] in ('"', "'") and len(val) >= 2 and val[-1] == val[0]:
        return val[1:-1].strip()
    if " #" in val:
        val = val.split(" #", 1)[0].strip()
    return val.strip('"').strip("'").strip()


def _parse_yaml_inline_list(raw_inner: str) -> list[str]:
    items: list[str] = []
    buf: list[str] = []
    quote: str | None = None
    for ch in raw_inner:
        if quote:
            if ch == quote:
                quote = None
            buf.append(ch)
        elif ch in ('"', "'"):
            quote = ch
            buf.append(ch)
        elif ch == ",":
            item = _unquote_yaml_scalar("".join(buf))
            if item:
                items.append(item)
            buf.clear()
        else:
            buf.append(ch)
    tail = _unquote_yaml_scalar("".join(buf))
    if tail:
        items.append(tail)
    return items


def _parse_yaml_flow_mapping(line: str) -> dict[str, str]:
    """解析单行 YAML flow-style 映射（如 - { name: "Proxy", type: select, proxies: [A, B] }）。"""
    start = line.find("{")
    end = line.rfind("}")
    if start < 0 or end <= start:
        return {}
    body = line[start + 1 : end]
    pairs: dict[str, str] = {}
    parts: list[str] = []
    buf: list[str] = []
    depth_sq = 0
    depth_br = 0
    quote: str | None = None
    for ch in body:
        if quote:
            if ch == quote:
                quote = None
            buf.append(ch)
        elif ch in ('"', "'"):
            quote = ch
            buf.append(ch)
        elif ch == "[":
            depth_sq += 1
            buf.append(ch)
        elif ch == "]":
            depth_sq = max(0, depth_sq - 1)
            buf.append(ch)
        elif ch == "{":
            depth_br += 1
            buf.append(ch)
        elif ch == "}":
            depth_br = max(0, depth_br - 1)
            buf.append(ch)
        elif ch == "," and depth_sq == 0 and depth_br == 0:
            parts.append("".join(buf))
            buf.clear()
        else:
            buf.append(ch)
    if buf:
        parts.append("".join(buf))
    for part in parts:
        if ":" not in part:
            continue
        k, v = part.split(":", 1)
        key = _unquote_yaml_scalar(k)
        if key:
            pairs[key] = v.strip()
    return pairs


def extract_yaml_proxy_signature(yaml_text: str) -> dict:
    """纯 Python 解析目标 YAML 的代理结构签名（支持 block-style 与 flow-style；不读取地址/密码/UUID）。"""
    proxy_names: set[str] = set()
    group_names: set[str] = set()
    proxy_group_members: list[str] = []
    proxy_group_uses_provider = False
    dialer_proxies: dict[str, str] = {}
    has_proxy_providers = False

    section = ""
    cur_name = ""
    in_group_proxies = False
    group_proxies_indent = -1
    in_group_use = False
    group_use_indent = -1

    for raw_line in yaml_text.splitlines():
        stripped = raw_line.strip()
        if not stripped or stripped.startswith("#"):
            continue
        indent = len(raw_line) - len(raw_line.lstrip(" "))
        if indent == 0:
            key = stripped.split(":", 1)[0].strip()
            section = key if key in ("proxies", "proxy-groups", "proxy-providers") else ""
            cur_name = ""
            in_group_proxies = False
            in_group_use = False
            continue

        if section == "proxy-providers":
            if not stripped.startswith("#"):
                has_proxy_providers = True
            continue

        if section == "proxies":
            if re.match(r"^\s*-\s*\{", raw_line):
                fmap = _parse_yaml_flow_mapping(raw_line)
                pname = _unquote_yaml_scalar(fmap.get("name", ""))
                if pname:
                    proxy_names.add(pname)
                    dp = _unquote_yaml_scalar(fmap.get("dialer-proxy", ""))
                    if dp:
                        dialer_proxies[pname] = dp
                cur_name = ""
                continue
            m_item_name = re.match(r"^\s*-\s*name\s*:\s*(.+)$", raw_line)
            if m_item_name:
                cur_name = _unquote_yaml_scalar(m_item_name.group(1))
                if cur_name:
                    proxy_names.add(cur_name)
                continue
            if cur_name:
                m_dp = re.match(r"^\s+dialer-proxy\s*:\s*(.+)$", raw_line)
                if m_dp:
                    dp = _unquote_yaml_scalar(m_dp.group(1))
                    if dp:
                        dialer_proxies[cur_name] = dp

        elif section == "proxy-groups":
            if re.match(r"^\s*-\s*\{", raw_line):
                fmap = _parse_yaml_flow_mapping(raw_line)
                gname = _unquote_yaml_scalar(fmap.get("name", ""))
                cur_name = ""
                in_group_proxies = False
                in_group_use = False
                if gname:
                    group_names.add(gname)
                    use_val = fmap.get("use", "").strip()
                    if use_val and use_val != "[]":
                        has_proxy_providers = True
                        if gname == "Proxy":
                            proxy_group_uses_provider = True
                    if gname == "Proxy" and "proxies" in fmap:
                        raw_p = fmap["proxies"].strip()
                        if raw_p.startswith("[") and raw_p.endswith("]"):
                            proxy_group_members = _parse_yaml_inline_list(raw_p[1:-1])
                continue
            m_gname = re.match(r"^\s*-\s*name\s*:\s*(.+)$", raw_line)
            if m_gname:
                cur_name = _unquote_yaml_scalar(m_gname.group(1))
                in_group_proxies = False
                in_group_use = False
                if cur_name:
                    group_names.add(cur_name)
                continue
            if cur_name:
                m_use_inline = re.match(r"^\s+use\s*:\s*\[(.*)\]\s*$", raw_line)
                if m_use_inline:
                    in_group_use = False
                    if _parse_yaml_inline_list(m_use_inline.group(1)):
                        has_proxy_providers = True
                        if cur_name == "Proxy":
                            proxy_group_uses_provider = True
                    continue
                if re.match(r"^\s+use\s*:\s*$", raw_line):
                    in_group_use = True
                    group_use_indent = indent
                    in_group_proxies = False
                    continue
                if in_group_use:
                    if indent <= group_use_indent and not stripped.startswith("-"):
                        in_group_use = False
                    elif re.match(r"^\s*-\s*(.+)$", raw_line):
                        has_proxy_providers = True
                        if cur_name == "Proxy":
                            proxy_group_uses_provider = True
                        continue

            if cur_name == "Proxy":
                m_inline = re.match(r"^\s+proxies\s*:\s*\[(.*)\]\s*$", raw_line)
                if m_inline:
                    in_group_proxies = False
                    proxy_group_members = _parse_yaml_inline_list(m_inline.group(1))
                    continue
                if re.match(r"^\s+proxies\s*:\s*$", raw_line):
                    in_group_proxies = True
                    group_proxies_indent = indent
                    proxy_group_members = []
                    continue
                if in_group_proxies:
                    if indent <= group_proxies_indent and not stripped.startswith("-"):
                        in_group_proxies = False
                    else:
                        m_mem = re.match(r"^\s*-\s*(.+)$", raw_line)
                        if m_mem:
                            mem = _unquote_yaml_scalar(m_mem.group(1))
                            if mem:
                                proxy_group_members.append(mem)

    return {
        "group_names": group_names,
        "proxy_names": proxy_names,
        "proxy_group_members": proxy_group_members,
        "proxy_group_uses_provider": proxy_group_uses_provider,
        "dialer_proxies": dialer_proxies,
        "has_proxy_providers": has_proxy_providers,
    }


def preflight_check_live_config(
    yaml_text: str,
    api_url: str = DEFAULT_API_URL,
    secret: str = "",
) -> tuple[str, list[str]]:
    """热更新前只读预检：比对目标 YAML 与 FlClash 实时 /proxies 的代理结构。

    返回 (status, reasons):
    - status == "match": 结构一致，可安全热更新
    - status == "mismatch": 检测到结构差异
    - status == "unverified": API 异常或解析为空（无法确认，按不一致拦截）
    """
    target = extract_yaml_proxy_signature(yaml_text)
    if not target["group_names"] and not target["proxy_names"]:
        return (
            "unverified",
            ["目标主配置未能解析出任何代理组或节点（内容为空或格式不受支持），已按无法确认拦截"],
        )

    code, data, err = _api_request(api_url, "/proxies", secret=secret, timeout=2.5)
    if code != 200 or not isinstance(data, dict) or not isinstance(data.get("proxies"), dict):
        detail = (
            "需要 Secret 鉴权"
            if code == 401
            else (err or (f"HTTP {code}" if code else "无法连接 API 或超时"))
        )
        return "unverified", [f"无法获取 FlClash 实时代理列表（{detail}），已停止自动覆盖"]

    live_map: dict = data["proxies"]
    live_groups: set[str] = set()
    live_nodes: set[str] = set()
    live_provider_nodes: set[str] = set()
    live_dialer: dict[str, str] = {}
    live_proxy_members: list[str] = []

    for name, obj in live_map.items():
        if name in BUILTIN_PROXY_NAMES or not isinstance(obj, dict):
            continue
        ptype = str(obj.get("type") or "")
        if isinstance(obj.get("all"), list) or ptype in PROXY_GROUP_TYPES:
            live_groups.add(name)
            if name == "Proxy":
                live_proxy_members = [str(x) for x in (obj.get("all") or [])]
        else:
            live_nodes.add(name)
            prov_name = str(obj.get("provider-name") or "").strip()
            if prov_name:
                live_provider_nodes.add(name)
            dp = str(obj.get("dialer-proxy") or "").strip()
            if dp:
                live_dialer[name] = dp

    if not live_groups and not live_nodes:
        return "unverified", ["FlClash 实时 /proxies 未返回有效代理组或节点，已按无法确认拦截"]

    # 若目标配置声明了 proxy-providers，实时端由 provider 动态加载的节点（带 provider-name）不与静态 proxies 冲突
    comparable_live_nodes = (
        (live_nodes - live_provider_nodes) if target["has_proxy_providers"] else live_nodes
    )
    comparable_live_dialer = (
        {k: v for k, v in live_dialer.items() if k not in live_provider_nodes}
        if target["has_proxy_providers"]
        else live_dialer
    )

    reasons: list[str] = []
    if target["group_names"] != live_groups:
        only_live = sorted(live_groups - target["group_names"])
        only_target = sorted(target["group_names"] - live_groups)
        reasons.append(
            f"代理组集合不一致（运行中独有: {only_live or '无'}；目标配置独有: {only_target or '无'}）"
        )
    if target["proxy_names"] != comparable_live_nodes:
        only_live = sorted(comparable_live_nodes - target["proxy_names"])
        only_target = sorted(target["proxy_names"] - comparable_live_nodes)
        reasons.append(
            f"节点集合不一致（运行中独有: {only_live or '无'}；目标配置独有: {only_target or '无'}）"
        )
    if target["proxy_group_uses_provider"]:
        missing_static = [
            m for m in target["proxy_group_members"] if m not in live_proxy_members
        ]
        if missing_static:
            reasons.append(
                f"Proxy 组缺少目标静态成员（缺失: {missing_static}；运行中: {live_proxy_members}）"
            )
    elif target["proxy_group_members"] != live_proxy_members:
        reasons.append(
            f"Proxy 组成员列表不一致（运行中: {live_proxy_members}；目标配置: {target['proxy_group_members']}）"
        )
    if target["dialer_proxies"] != comparable_live_dialer:
        reasons.append(
            f"链式代理 dialer-proxy 配置不一致（运行中: {comparable_live_dialer or '无'}；目标配置: {target['dialer_proxies'] or '无'}）"
        )
    if reasons:
        return "mismatch", reasons
    return "match", []


def _backup_yaml_with_retention(
    path: Path, keep: int = BACKUP_KEEP_COUNT, *, backup_dir: Path | None = None
) -> Path | None:
    """写入前带时间戳备份到管理器 backups/ 目录（按原文件名区分，仅清理本工具生成的备份，保留最近 keep 份）。"""
    if not path.is_file():
        return None
    target_dir = backup_dir if backup_dir is not None else BACKUPS_DIR
    target_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    bak = target_dir / f"{path.name}.appproxy.bak-{ts}"
    seq = 1
    while bak.exists():
        bak = target_dir / f"{path.name}.appproxy.bak-{ts}-{seq:02d}"
        seq += 1
    bak.write_bytes(path.read_bytes())

    own_pat = re.compile(
        rf"^{re.escape(path.name)}\.appproxy\.bak-\d{{8}}-\d{{6}}(?:-\d{{2}})?$"
    )
    own_backups = sorted(
        (p for p in target_dir.iterdir() if p.is_file() and own_pat.match(p.name)),
        key=lambda p: p.name,
        reverse=True,
    )
    for stale in own_backups[max(1, keep) :]:
        try:
            stale.unlink()
        except OSError:
            pass
    return bak


def _replace_rules_block_in_text(
    text: str,
    sorted_exes: list[str],
    *,
    proxy_all: bool | None = None,
    strict_markers: bool = False,
) -> tuple[str, tuple[str, str]]:
    """仅替换起止标记间的 PROCESS-NAME 规则段（及按需更新 MATCH/QUIC），不改动代理组、节点、dns、tun。"""
    fallback = APP_PROXY_FALLBACK.search(text)
    if fallback is None:
        raise ValueError("配置缺少可切换的 MATCH,DIRECT 或 MATCH,Proxy 兜底规则。")
    marker_pair = _find_marker_pair(text)
    if marker_pair is None:
        if strict_markers:
            raise ValueError(
                "目标主配置缺少成对的规则段标记（# --- APP_PROXY_START/END --- 或 "
                "# --- NATIVE_APP_PROXY_START/END ---），为保护原配置已拒绝写入。"
            )
        marker_pair = (APP_PROXY_START, APP_PROXY_END)
        has_existing_pair = False
    else:
        has_existing_pair = True

    start_m, end_m = marker_pair
    if proxy_all is None:
        proxy_all = fallback["target"] == "Proxy"
    target = "Proxy" if proxy_all else "DIRECT"
    text = text[: fallback.start("target")] + target + text[fallback.end("target") :]
    quic_rule = f"# {APP_PROXY_QUIC_RULE}" if proxy_all else APP_PROXY_QUIC_RULE
    text = re.sub(
        rf"^([ \t]*)(?:# )?{re.escape(APP_PROXY_QUIC_RULE)}[ \t]*$",
        lambda match: match[1] + quic_rule,
        text,
        count=1,
        flags=re.MULTILINE,
    )

    rule_lines = [f"  - PROCESS-NAME,{exe},Proxy" for exe in sorted_exes]
    block_body = "\n".join(rule_lines)
    new_block = (
        f"  {start_m}\n{block_body}\n  {end_m}"
        if block_body
        else f"  {start_m}\n  {end_m}"
    )
    if has_existing_pair:
        pattern = re.compile(
            rf"^[ \t]*{re.escape(start_m)}[ \t]*$.*?^[ \t]*{re.escape(end_m)}[ \t]*$",
            re.MULTILINE | re.DOTALL,
        )
        updated_text = pattern.sub(new_block, text, count=1)
    else:
        updated_text = APP_PROXY_FALLBACK.sub(
            lambda match: new_block + "\n" + match[0], text, count=1
        )
    return updated_text, marker_pair


def configured_proxy_all(config_path: Path) -> bool:
    if not config_path.is_file():
        return False
    fallback = APP_PROXY_FALLBACK.search(config_path.read_text(encoding="utf-8"))
    return fallback is not None and fallback["target"] == "Proxy"


def sync_per_app_config(
    exes: list[str],
    config_path: Path | None = None,
    *,
    proxy_all: bool | None = None,
    strict_markers: bool = False,
    profiles_dir: Path | None = None,
    backup_dir: Path | None = None,
) -> tuple[str, list[tuple[str, str]]]:
    """将勾选的进程规则内联写入主配置文件，并仅同步同标记且同结构的 FlClash profiles 副本。

    返回 (updated_text, profile_sync_errors)，其中 profile_sync_errors 为 [(文件名, 失败原因), ...]。
    """
    if config_path is None:
        config_path = resolve_per_app_config_file()
    if not config_path.exists():
        raise FileNotFoundError(
            f"未找到配置文件 {config_path}，请在右上角「设置」中确认主配置文件路径。"
        )
    clean_exes = [e for e in exes if e.lower() not in PROXY_SELF_EXES]
    sorted_exes = sorted(set(clean_exes), key=str.lower)

    text = config_path.read_text(encoding="utf-8")
    updated_text, marker_pair = _replace_rules_block_in_text(
        text, sorted_exes, proxy_all=proxy_all, strict_markers=strict_markers
    )
    main_sig = extract_yaml_proxy_signature(updated_text)

    _backup_yaml_with_retention(config_path, keep=BACKUP_KEEP_COUNT, backup_dir=backup_dir)
    config_path.write_text(updated_text, encoding="utf-8")

    # 收紧 profiles/*.yaml 同步范围：仅同步包含同一对标记且代理组/节点结构与主配置一致的副本；备份统一写到管理器 backups/
    profile_sync_errors: list[tuple[str, str]] = []
    target_profiles_dir = (
        profiles_dir if profiles_dir is not None else (FLCLASH_DATA_DIR / "profiles")
    )
    if target_profiles_dir.is_dir():
        for pf in sorted(target_profiles_dir.glob("*.yaml"), key=lambda x: x.name.lower()):
            try:
                pf_text = pf.read_text(encoding="utf-8", errors="ignore")
                if _find_marker_pair(pf_text) != marker_pair:
                    continue
                if extract_yaml_proxy_signature(pf_text) != main_sig:
                    continue
                pf_updated, _ = _replace_rules_block_in_text(
                    pf_text, sorted_exes, proxy_all=proxy_all, strict_markers=True
                )
                _backup_yaml_with_retention(pf, keep=BACKUP_KEEP_COUNT, backup_dir=backup_dir)
                pf.write_text(pf_updated, encoding="utf-8")
            except Exception as exc:
                profile_sync_errors.append((pf.name, str(exc)))

    return updated_text, profile_sync_errors


def _api_request(
    api_url: str,
    endpoint: str,
    method: str = "GET",
    secret: str = "",
    timeout: float = 2.0,
    json_body: dict | None = None,
) -> tuple[int, dict | None, str]:
    url = f"{api_url.rstrip('/')}/{endpoint.lstrip('/')}"
    headers = {"Content-Type": "application/json"}
    if secret:
        headers["Authorization"] = f"Bearer {secret}"
    if json_body is not None:
        data = json.dumps(json_body).encode("utf-8")
    elif method in ("PUT", "POST"):
        data = b""
    else:
        data = None
    req = urllib.request.Request(url, data=data, method=method, headers=headers)
    # 绕过系统代理直连本机控制器端口
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="ignore").strip()
            parsed = json.loads(raw) if raw else None
            return resp.status, parsed, ""
    except urllib.error.HTTPError as exc:
        err_body = ""
        try:
            err_body = exc.read().decode("utf-8", errors="ignore").strip()
        except Exception:
            pass
        return exc.code, None, err_body or f"HTTP {exc.code}: {exc.reason}"
    except Exception as exc:
        return 0, None, str(exc)


def apply_per_app_config_live(
    yaml_text: str,
    api_url: str = DEFAULT_API_URL,
    secret: str = "",
    default_node: str = "",
) -> tuple[bool, str]:
    """通过 Mihomo RESTful API (PUT /configs?force=false) 热加载内联分应用配置。"""
    # 保留当前控制器地址和密钥，防止重载后 9090 端口或密钥变化
    ctrl_host_port = re.sub(r"^https?://", "", api_url.strip()).rstrip("/")
    payload_text = re.sub(
        r'^external-controller:\s*.*$',
        f'external-controller: "{ctrl_host_port}"',
        yaml_text,
        flags=re.MULTILINE,
    )
    payload_text = re.sub(
        r'^secret:\s*.*$',
        f'secret: "{secret}"',
        payload_text,
        flags=re.MULTILINE,
    )

    # 记住当前 Proxy 选中的非直连节点（未选中时优先使用配置中的默认出口节点，否则回退到 Fallback 或首个可用节点）
    prev_now = ""
    p_code, p_data, _ = _api_request(api_url, "/proxies/Proxy", secret=secret, timeout=1.5)
    if p_code == 200 and isinstance(p_data, dict):
        cur_now = p_data.get("now") or ""
        if cur_now and cur_now != "DIRECT":
            prev_now = cur_now

    code, _, err = _api_request(
        api_url,
        "/configs?force=false",
        method="PUT",
        secret=secret,
        timeout=4.0,
        json_body={"payload": payload_text},
    )
    if 200 <= code < 300:
        configured_default = default_node.strip()
        target_node = prev_now or configured_default or "Fallback"
        p2_code, p2_data, _ = _api_request(
            api_url, "/proxies/Proxy", secret=secret, timeout=1.5
        )
        if p2_code == 200 and isinstance(p2_data, dict):
            candidates = p2_data.get("all") or []
            non_direct = [c for c in candidates if c != "DIRECT"]
            if prev_now and prev_now in candidates:
                target_node = prev_now
            elif configured_default and configured_default in candidates:
                target_node = configured_default
            elif "Fallback" in candidates:
                target_node = "Fallback"
            elif non_direct:
                target_node = non_direct[0]
        _api_request(
            api_url,
            "/proxies/Proxy",
            method="PUT",
            secret=secret,
            timeout=1.5,
            json_body={"name": target_node},
        )
        return True, f"已热更新到 FlClash（当前通道策略: {target_node}）"
    if code == 401:
        return False, "9090 接口需要鉴权密钥 (Secret)，请在右上角「API 设置」中填写"
    if code > 0:
        return False, f"FlClash API 错误 ({err})"
    return (
        False,
        "未检测到 FlClash 9090 热更新接口（规则已写入配置文件，导入或重开 FlClash 后生效）",
    )


def close_stale_connections(
    api_url: str = DEFAULT_API_URL,
    secret: str = "",
    *,
    target_processes: set[str] | None = None,
    exclude_processes: set[str] | None = None,
    current_whitelist: set[str] | None = None,
    proxy_all: bool | None = None,
) -> int:
    """热更新成功后，精准断开本次变更进程（或规则已失效）的旧活跃连接，使切换即时生效而不影响其他软件。"""
    targets = {p.lower() for p in (target_processes or set())}
    excludes = {p.lower() for p in exclude_processes} if exclude_processes is not None else None
    wl = {p.lower() for p in current_whitelist} if current_whitelist is not None else None

    if not targets and excludes is None and wl is None:
        return 0

    code, data, _ = _api_request(api_url, "/connections", secret=secret, timeout=1.5)
    if code != 200 or not isinstance(data, dict):
        return 0

    ids_to_close: list[str] = []
    for conn in data.get("connections") or []:
        cid = str(conn.get("id") or "").strip()
        if not cid:
            continue
        meta = conn.get("metadata") or {}
        proc = str(meta.get("process") or "").strip().lower()
        if not proc or proc in PROXY_SELF_EXES:
            continue

        should_close = False
        if proc in targets:
            should_close = True
        elif excludes is not None and proc not in excludes:
            should_close = True
        elif wl is not None and proxy_all is False:
            rule = str(conn.get("rule") or "")
            chains = [str(c) for c in (conn.get("chains") or [])]
            if proc not in wl and rule == "ProcessName" and "Proxy" in chains:
                should_close = True
            elif proc in wl and rule == "Match" and "DIRECT" in chains:
                should_close = True

        if should_close:
            ids_to_close.append(cid)

    closed = 0
    for cid in ids_to_close:
        d_code, _, _ = _api_request(
            api_url, f"/connections/{cid}", method="DELETE", secret=secret, timeout=1.0
        )
        if 200 <= d_code < 300:
            closed += 1
    return closed


def hot_reload_config(
    yaml_text: str | None = None,
    *,
    config_path: Path | None = None,
    custom_config_path: str = "",
    api_url: str = DEFAULT_API_URL,
    secret: str = "",
    default_node: str = "",
    confirm_callback: callable | None = None,
    dry_run: bool = False,
    close_processes: set[str] | None = None,
    close_non_whitelist: set[str] | None = None,
    current_whitelist: set[str] | None = None,
    proxy_all: bool | None = None,
) -> tuple[bool, str, str]:
    """唯一热更新入口：强制先执行只读结构预检，保存、托盘、设置弹窗、auto_apply 均统一走此函数。

    返回 (ok, message, preflight_status)。
    """
    cfg_path = config_path if config_path is not None else resolve_per_app_config_file(custom_config_path)
    if yaml_text is None:
        if not cfg_path.is_file():
            return False, f"未找到主配置文件：{cfg_path}", "unverified"
        try:
            yaml_text = cfg_path.read_text(encoding="utf-8")
        except Exception as exc:
            return False, f"无法读取主配置文件 {cfg_path.name}：{exc}", "unverified"

    pf_status, pf_reasons = preflight_check_live_config(
        yaml_text, api_url=api_url, secret=secret
    )
    if dry_run:
        if pf_status == "match":
            return True, f"API 在线且主配置（{cfg_path.name}）与 FlClash 运行结构一致", pf_status
        return False, f"主配置（{cfg_path.name}）预检未通过：{pf_reasons[0]}", pf_status

    if pf_status != "match":
        if confirm_callback is None:
            return False, f"已拦截自动热更新：{pf_reasons[0]}", pf_status
        if not confirm_callback(cfg_path, pf_status, pf_reasons):
            return False, "已取消热更新（本地配置已安全保存）", pf_status

    ok, msg = apply_per_app_config_live(
        yaml_text,
        api_url=api_url,
        secret=secret,
        default_node=default_node,
    )
    if ok:
        closed = close_stale_connections(
            api_url=api_url,
            secret=secret,
            target_processes=close_processes,
            exclude_processes=close_non_whitelist,
            current_whitelist=current_whitelist,
            proxy_all=proxy_all,
        )
        if closed > 0:
            msg = f"{msg}，已自动断开 {closed} 条旧连接"
    return ok, msg, pf_status


def reload_mihomo_provider(
    api_url: str = DEFAULT_API_URL,
    provider: str = PROVIDER_NAME,
    secret: str = "",
    default_node: str = "",
    custom_config_path: str = "",
    confirm_callback: callable | None = None,
) -> tuple[bool, str]:
    """兼容旧接口：统一走带预检的 hot_reload_config 入口。"""
    cfg_file = resolve_per_app_config_file(custom_config_path)
    if cfg_file.exists():
        ok, msg, _ = hot_reload_config(
            config_path=cfg_file,
            api_url=api_url,
            secret=secret,
            default_node=default_node,
            confirm_callback=confirm_callback,
        )
        return ok, msg
    code, _, err = _api_request(
        api_url, f"/providers/rules/{provider}", method="PUT", secret=secret, timeout=3.0
    )
    if 200 <= code < 300:
        return True, "已热更新到 FlClash，规则立即生效"
    return False, err or "未检测到 FlClash API"


def inspect_flclash_environment(
    api_url: str, secret: str, running_keys: set[str] | None = None
) -> FlClashEnvStatus:
    """只读检查 FlClash 本地配置文件状态与实时 API 连通性。"""
    status = FlClashEnvStatus()
    if running_keys is not None:
        status.flclash_running = any(
            k in running_keys for k in ("flclash.exe", "flclashcore.exe")
        )

    runtime_cfg = FLCLASH_DATA_DIR / "config.yaml"
    prefs_file = FLCLASH_DATA_DIR / "shared_preferences.json"

    if FLCLASH_DATA_DIR.exists():
        status.flclash_installed = True

    if runtime_cfg.exists():
        try:
            text = runtime_cfg.read_text(encoding="utf-8", errors="ignore")
            status.per_app_profile_active = bool(
                re.search(r'^\s*-\s*["\']?MATCH,DIRECT["\']?\s*$', text, re.MULTILINE)
            )
            m_mode = re.search(r'^mode:\s*["\']?(\w+)["\']?', text, re.MULTILINE)
            if m_mode:
                status.mode = m_mode.group(1)
            m_ctrl = re.search(
                r'^external-controller:\s*["\']?([^"\'\r\n]*)["\']?', text, re.MULTILINE
            )
            if m_ctrl:
                status.detected_controller = m_ctrl.group(1).strip()
            m_tun = re.search(
                r'^tun:\s*\r?\n(?:[ \t]+.*\r?\n)*?[ \t]+enable:\s*(true|false)',
                text,
                re.MULTILINE | re.IGNORECASE,
            )
            if m_tun:
                status.tun_enabled = m_tun.group(1).lower() == "true"
        except Exception:
            pass

    if prefs_file.exists():
        try:
            outer = json.loads(prefs_file.read_text(encoding="utf-8", errors="ignore"))
            cfg_str = outer.get("flutter.config", "")
            if cfg_str:
                inner = json.loads(cfg_str)
                net_props = inner.get("networkProps") or {}
                if "systemProxy" in net_props:
                    status.system_proxy_enabled = bool(net_props["systemProxy"])
                patch = inner.get("patchClashConfig") or {}
                if not status.detected_controller and patch.get("external-controller"):
                    status.detected_controller = str(patch["external-controller"]).strip()
        except Exception:
            pass

    code, ver_data, err = _api_request(api_url, "/version", secret=secret, timeout=1.2)
    if code == 200 and isinstance(ver_data, dict):
        status.api_online = True
        status.api_version = str(ver_data.get("version", ""))
        status.flclash_running = True

        # 实时检查当前运行规则是否已是白名单模式（以 MATCH -> DIRECT 兜底）
        r_code, r_data, _ = _api_request(api_url, "/rules", secret=secret, timeout=1.2)
        if r_code == 200 and isinstance(r_data, dict):
            rules_list = r_data.get("rules") or []
            if rules_list:
                last_rule = rules_list[-1]
                has_match_direct = (
                    last_rule.get("type") == "Match" and last_rule.get("proxy") == "DIRECT"
                )
                status.per_app_profile_active = has_match_direct
                status.proxy_all_active = (
                    last_rule.get("type") == "Match" and last_rule.get("proxy") == "Proxy"
                )

        # 检查实时 TUN 与模式
        cfg_code, cfg_data, _ = _api_request(api_url, "/configs", secret=secret, timeout=1.2)
        if cfg_code == 200 and isinstance(cfg_data, dict):
            if "mode" in cfg_data:
                status.mode = str(cfg_data["mode"])
            tun_obj = cfg_data.get("tun")
            if isinstance(tun_obj, dict) and "enable" in tun_obj:
                status.tun_enabled = bool(tun_obj["enable"])

        # 顺便获取 Mihomo 实时连接中的进程名与路径
        c_code, c_data, _ = _api_request(
            api_url, "/connections", secret=secret, timeout=1.2
        )
        if c_code == 200 and isinstance(c_data, dict):
            for conn in c_data.get("connections") or []:
                meta = conn.get("metadata") or {}
                proc = (meta.get("process") or "").strip()
                proc_path = (meta.get("processPath") or "").strip()
                if proc and proc.lower().endswith(".exe"):
                    prev = status.live_net_processes.get(proc.lower())
                    if not prev or (proc_path and not prev[1]):
                        status.live_net_processes[proc.lower()] = (proc, proc_path)
    elif code == 401:
        status.api_online = False
        status.api_error = "需要 Secret 鉴权"
        status.flclash_running = True
    else:
        status.api_error = err or "未监听"

    return status


# --- Win32 原生高速进程与联网扫描 ---

TH32CS_SNAPPROCESS = 0x00000002
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value


class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wt.DWORD),
        ("cntUsage", wt.DWORD),
        ("th32ProcessID", wt.DWORD),
        ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
        ("th32ModuleID", wt.DWORD),
        ("cntThreads", wt.DWORD),
        ("th32ParentProcessID", wt.DWORD),
        ("pcPriClassBase", wt.LONG),
        ("dwFlags", wt.DWORD),
        ("szExeFile", wt.WCHAR * 260),
    ]


def scan_net_active_pids() -> set[int]:
    """快速获取当前存在非回环网络连接（TCP/UDP）的 PID 集合。"""
    pids: set[int] = set()
    startupinfo = subprocess.STARTUPINFO()
    startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    try:
        output = subprocess.check_output(
            ["netstat", "-ano"],
            startupinfo=startupinfo,
            text=True,
            encoding="mbcs",
            errors="ignore",
            timeout=4,
        )
    except Exception:
        return pids

    for line in output.splitlines():
        parts = line.split()
        if len(parts) < 4:
            continue
        proto = parts[0].upper()
        if proto not in ("TCP", "UDP"):
            continue
        local_addr = parts[1]
        if local_addr.startswith(("127.", "[::1]", "0.0.0.0:0", "[::]:0")):
            continue
        pid_str = parts[-1]
        if pid_str.isdigit():
            pid = int(pid_str)
            if pid > 4:
                pids.add(pid)
    return pids


def _friendly_process_name(exe: str, full_path: str) -> str:
    """为类似 language_server.exe 的通用子进程名补充所属应用目录提示。"""
    base = exe[:-4] if exe.lower().endswith(".exe") else exe
    if not full_path:
        return base
    generic = {"language_server", "node", "python", "java", "javaw", "helper", "updater", "worker"}
    if base.lower() in generic or "server" in base.lower():
        skip_parts = {
            "bin",
            "app",
            "apps",
            "resources",
            "win32",
            "x64",
            "x86",
            "program files",
            "program files (x86)",
            "programs",
            "local",
            "appdata",
            "versions",
        }
        parts = Path(full_path).parts[:-1]
        for part in reversed(parts):
            low = part.lower()
            if low in skip_parts or low.endswith(":") or re.match(r"^[0-9a-f]{8,}$", low) or re.match(r"^v?\d+\.\d+", low):
                continue
            return f"{base} ({part})"
    return base


def scan_running_processes(net_pids: set[int] | None = None) -> dict[str, AppEntry]:
    """通过 Win32 Toolhelp32 + QueryFullProcessImageNameW 扫描运行进程与完整路径。"""
    entries: dict[str, AppEntry] = {}
    if net_pids is None:
        net_pids = scan_net_active_pids()

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateToolhelp32Snapshot.restype = wt.HANDLE
    k32.QueryFullProcessImageNameW.argtypes = [
        wt.HANDLE,
        wt.DWORD,
        wt.LPWSTR,
        ctypes.POINTER(wt.DWORD),
    ]

    snap = k32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
    if snap == INVALID_HANDLE_VALUE:
        return entries

    try:
        pe = _PROCESSENTRY32W()
        pe.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
        ok = k32.Process32FirstW(snap, ctypes.byref(pe))
        while ok:
            pid = pe.th32ProcessID
            exe = pe.szExeFile.strip()
            if pid > 4 and exe.lower().endswith(".exe"):
                key = exe.lower()
                if key not in SYSTEM_NOISE_EXES:
                    full_path = ""
                    h_proc = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
                    if h_proc:
                        try:
                            buf = ctypes.create_unicode_buffer(1024)
                            size = wt.DWORD(1024)
                            if k32.QueryFullProcessImageNameW(h_proc, 0, buf, ctypes.byref(size)):
                                full_path = buf.value
                        finally:
                            k32.CloseHandle(h_proc)

                    is_net = pid in net_pids
                    if key not in entries:
                        sources = {"运行中"}
                        if is_net:
                            sources.add("联网中")
                        entries[key] = AppEntry(
                            exe=exe,
                            display_name=_friendly_process_name(exe, full_path),
                            exe_path=full_path,
                            running=True,
                            net_active=is_net,
                            sources=sources,
                        )
                    else:
                        if full_path and not entries[key].exe_path:
                            entries[key].exe_path = full_path
                        if is_net:
                            entries[key].net_active = True
                            entries[key].sources.add("联网中")
            ok = k32.Process32NextW(snap, ctypes.byref(pe))
    finally:
        k32.CloseHandle(snap)

    return entries


def scan_shortcuts() -> dict[str, AppEntry]:
    """解析开始菜单与桌面 .lnk 快捷方式，获取应用名称、.exe 名及完整路径。"""
    entries: dict[str, AppEntry] = {}
    dirs = [
        (os.path.join(os.environ.get("ProgramData", ""), "Microsoft", "Windows", "Start Menu", "Programs"), "开始菜单"),
        (os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Start Menu", "Programs"), "开始菜单"),
        (os.path.join(os.environ.get("USERPROFILE", ""), "Desktop"), "桌面快捷方式"),
        (os.path.join(os.environ.get("PUBLIC", ""), "Desktop"), "桌面快捷方式"),
    ]

    pythoncom.CoInitialize()
    shell = None
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        for base_dir, source_label in dirs:
            if not base_dir or not os.path.isdir(base_dir):
                continue
            for root, _, files in os.walk(base_dir):
                for fname in files:
                    if not fname.lower().endswith(".lnk"):
                        continue
                    lnk_path = os.path.join(root, fname)
                    sc = None
                    try:
                        sc = shell.CreateShortcut(lnk_path)
                        target = (sc.TargetPath or "").strip()
                        if not target or not target.lower().endswith(".exe"):
                            continue
                        exe = os.path.basename(target)
                        key = exe.lower()
                        if key in SYSTEM_NOISE_EXES:
                            continue
                        display_name = os.path.splitext(fname)[0].strip()
                        lower_name = display_name.lower()
                        if any(bad in lower_name for bad in UNINSTALL_KEYWORDS):
                            continue
                        if key not in entries:
                            entries[key] = AppEntry(
                                exe=exe,
                                display_name=display_name or exe[:-4],
                                exe_path=target if os.path.isfile(target) else "",
                                sources={source_label},
                            )
                        else:
                            entries[key].sources.add(source_label)
                            if not entries[key].exe_path and os.path.isfile(target):
                                entries[key].exe_path = target
                    except Exception:
                        pass
                    finally:
                        sc = None
    except Exception:
        pass
    finally:
        shell = None
        gc.collect()
        pythoncom.CoUninitialize()

    return entries


def _extract_exe_and_path(raw: str) -> tuple[str | None, str]:
    if not raw:
        return None, ""
    cleaned = raw.strip()
    # 移除类似 ",0" 的图标索引后缀
    cleaned = re.sub(r",\s*-?\d+$", "", cleaned).strip().strip('"')
    match = re.search(r'([A-Za-z]:\\[^"]*?\.exe|[^\\/"\s]+\.exe)', cleaned, re.IGNORECASE)
    if not match:
        return None, ""
    candidate = match.group(1).strip().strip('"')
    exe_name = os.path.basename(candidate)
    if exe_name.lower() in SYSTEM_NOISE_EXES:
        return None, ""
    if any(bad in exe_name.lower() for bad in ("unins", "setup", "install")):
        return None, ""
    full_path = candidate if os.path.isfile(candidate) else ""
    return exe_name, full_path


def scan_registry_apps() -> dict[str, AppEntry]:
    """从 Windows 注册表卸载项中读取已安装软件的 DisplayName、.exe 与路径。"""
    entries: dict[str, AppEntry] = {}
    reg_paths = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        (
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall",
        ),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
    ]
    for root, subkey_path in reg_paths:
        try:
            with winreg.OpenKey(root, subkey_path) as key:
                count = winreg.QueryInfoKey(key)[0]
                for i in range(count):
                    try:
                        sub_name = winreg.EnumKey(key, i)
                        with winreg.OpenKey(key, sub_name) as sub:
                            try:
                                display_name = str(
                                    winreg.QueryValueEx(sub, "DisplayName")[0]
                                ).strip()
                            except OSError:
                                continue
                            if any(
                                bad in display_name.lower() for bad in UNINSTALL_KEYWORDS
                            ):
                                continue
                            display_icon = ""
                            try:
                                display_icon = str(
                                    winreg.QueryValueEx(sub, "DisplayIcon")[0]
                                ).strip()
                            except OSError:
                                pass
                            exe, full_path = _extract_exe_and_path(display_icon)
                            if not exe:
                                continue
                            k = exe.lower()
                            if k not in entries:
                                entries[k] = AppEntry(
                                    exe=exe,
                                    display_name=display_name or exe[:-4],
                                    exe_path=full_path,
                                    sources={"已安装"},
                                )
                            elif full_path and not entries[k].exe_path:
                                entries[k].exe_path = full_path
                    except OSError:
                        continue
        except OSError:
            continue
    return entries


def collect_all_apps(existing_exes: list[str]) -> dict[str, AppEntry]:
    """合并已勾选规则、运行中/联网进程、开始菜单/桌面快捷方式与注册表应用。"""
    merged: dict[str, AppEntry] = {}

    def merge_from(source_map: dict[str, AppEntry]) -> None:
        for k, entry in source_map.items():
            if k not in merged:
                merged[k] = entry
            else:
                existing = merged[k]
                existing.running = existing.running or entry.running
                existing.net_active = existing.net_active or entry.net_active
                existing.sources.update(entry.sources)
                if entry.exe_path and not existing.exe_path:
                    existing.exe_path = entry.exe_path
                # 优先保留更有意义的完整应用名称
                base = existing.exe[:-4].lower() if existing.exe.lower().endswith(".exe") else existing.exe.lower()
                if (
                    existing.display_name.lower() == base
                    and entry.display_name.lower() != base
                ):
                    existing.display_name = entry.display_name

    merge_from(scan_shortcuts())
    merge_from(scan_registry_apps())
    merge_from(scan_running_processes())

    for exe in existing_exes:
        k = exe.lower()
        if k in PROXY_SELF_EXES:
            continue
        if k not in merged:
            merged[k] = AppEntry(
                exe=exe,
                display_name=exe[:-4] if exe.lower().endswith(".exe") else exe,
                sources={"当前规则"},
            )
        else:
            merged[k].sources.add("当前规则")

    for self_k in PROXY_SELF_EXES:
        merged.pop(self_k, None)

    return merged


# --- 图标提取与矢量徽章生成 ---


def create_app_badge_icon(size: int = 64) -> Image.Image:
    """生成美化版应用图标（渐变圆角方徽章 + 半透明盾牌 + 分流路由节点符号）。"""
    S = max(128, size * 4)

    # 1. 对角渐变底色：深海蓝 -> 靛蓝 -> 青蓝高光
    grad = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    px = grad.load()
    c1 = (32, 108, 250)
    c2 = (92, 68, 238)
    c3 = (12, 194, 232)
    for y in range(S):
        fy = y / max(1, S - 1)
        for x in range(S):
            fx = x / max(1, S - 1)
            t = 0.56 * fx + 0.44 * fy
            if t < 0.55:
                u = t / 0.55
                r = int(c1[0] * (1 - u) + c2[0] * u)
                g = int(c1[1] * (1 - u) + c2[1] * u)
                b = int(c1[2] * (1 - u) + c2[2] * u)
            else:
                u = (t - 0.55) / 0.45
                r = int(c2[0] * (1 - u) + c3[0] * u)
                g = int(c2[1] * (1 - u) + c3[1] * u)
                b = int(c2[2] * (1 - u) + c3[2] * u)
            px[x, y] = (r, g, b, 255)

    pad = int(S * 0.05)
    radius = int(S * 0.25)
    mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(mask).rounded_rectangle([pad, pad, S - pad, S - pad], radius=radius, fill=255)

    bg = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bg.paste(grad, (0, 0), mask)

    # 柔和顶部高光（带羽化，无硬边界）
    gloss = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(gloss).ellipse(
        [-S * 0.08, -S * 0.28, S * 0.92, S * 0.48], fill=(255, 255, 255, 38)
    )
    gloss = gloss.filter(ImageFilter.GaussianBlur(radius=S * 0.08))
    bg = Image.alpha_composite(
        bg, Image.composite(gloss, Image.new("RGBA", (S, S), (0, 0, 0, 0)), mask)
    )

    # 细腻玻璃感内描边
    border_layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(border_layer).rounded_rectangle(
        [pad, pad, S - pad, S - pad],
        radius=radius,
        outline=(255, 255, 255, 75),
        width=max(2, int(S * 0.018)),
    )
    bg = Image.alpha_composite(bg, border_layer)

    # 2. 中心半透明盾牌轮廓
    shield_layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shield_layer)
    cx = S * 0.50
    shield_pts = [
        (cx, S * 0.17),
        (S * 0.77, S * 0.26),
        (S * 0.74, S * 0.56),
        (cx, S * 0.84),
        (S * 0.26, S * 0.56),
        (S * 0.23, S * 0.26),
    ]
    sd.polygon(shield_pts, fill=(255, 255, 255, 28), outline=(255, 255, 255, 115))
    bg = Image.alpha_composite(bg, shield_layer)

    # 3. 前景圆角分流路由徽章（带柔和投影）
    def draw_round_line(draw_ctx, p1, p2, col, width):
        draw_ctx.line([p1, p2], fill=col, width=width)
        r = width / 2.0
        for px0, py0 in (p1, p2):
            draw_ctx.ellipse([px0 - r, py0 - r, px0 + r, py0 + r], fill=col)

    glyph_shadow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    gsh = ImageDraw.Draw(glyph_shadow)
    glyph = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    gd2 = ImageDraw.Draw(glyph)

    lw = max(4, int(S * 0.072))
    branch_w = max(3, int(lw * 0.65))
    p_bot = (S * 0.50, S * 0.72)
    p_mid = (S * 0.50, S * 0.53)
    p_top = (S * 0.50, S * 0.30)
    arrow_l = (S * 0.34, S * 0.44)
    arrow_r = (S * 0.66, S * 0.44)
    nodes = [(S * 0.32, S * 0.64), (S * 0.68, S * 0.64)]
    nr = S * 0.068

    for draw_ctx, col, dy in (
        (gsh, (8, 16, 56, 115), S * 0.025),
        (gd2, (255, 255, 255, 255), 0.0),
    ):
        draw_round_line(draw_ctx, (p_bot[0], p_bot[1] + dy), (p_top[0], p_top[1] + dy), col, lw)
        draw_round_line(draw_ctx, (arrow_l[0], arrow_l[1] + dy), (p_top[0], p_top[1] + dy), col, lw)
        draw_round_line(draw_ctx, (p_top[0], p_top[1] + dy), (arrow_r[0], arrow_r[1] + dy), col, lw)
        for nx, ny in nodes:
            draw_round_line(draw_ctx, (p_mid[0], p_mid[1] + dy), (nx, ny + dy), col, branch_w)
            draw_ctx.ellipse([nx - nr, ny - nr + dy, nx + nr, ny + nr + dy], fill=col)

    nr_inner = S * 0.034
    for nx, ny in nodes:
        gd2.ellipse(
            [nx - nr_inner, ny - nr_inner, nx + nr_inner, ny + nr_inner],
            fill=(52, 224, 255, 255),
        )

    glyph_shadow = glyph_shadow.filter(ImageFilter.GaussianBlur(radius=max(2, S * 0.02)))
    bg = Image.alpha_composite(bg, glyph_shadow)
    bg = Image.alpha_composite(bg, glyph)

    return bg.resize((size, size), Image.Resampling.LANCZOS)


SINGLE_INSTANCE_MUTEX = "Local\\FlClashAppProxyManager_SingleInstance_v1"
SINGLE_INSTANCE_WND_CLASS = "FlClashAppProxyManager_IPC_Window_v1"
WM_WAKE_EXISTING = win32con.WM_USER + 21


class SingleInstanceGuard:
    """基于 Win32 命名互斥锁与隐藏消息窗口的单实例守护与前置唤起机制。"""

    def __init__(self) -> None:
        self._mutex = None
        self._hwnd: int | None = None
        self._cls_atom = None
        self._thread: threading.Thread | None = None
        self._ready = threading.Event()
        self._on_wake: callable | None = None

    def acquire_or_wake_existing(self) -> bool:
        """获取单实例锁；若已有实例运行，则向其发送唤起消息并返回 False。"""
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateMutexW.argtypes = [ctypes.c_void_p, wt.BOOL, wt.LPCWSTR]
        k32.CreateMutexW.restype = wt.HANDLE
        handle = k32.CreateMutexW(None, False, SINGLE_INSTANCE_MUTEX)
        err = ctypes.get_last_error()
        if not handle:
            return True
        if err == 183:  # ERROR_ALREADY_EXISTS
            k32.CloseHandle(handle)
            self._wake_existing_instance()
            return False
        self._mutex = handle
        return True

    def _wake_existing_instance(self) -> None:
        hwnd = win32gui.FindWindowEx(
            win32con.HWND_MESSAGE, 0, SINGLE_INSTANCE_WND_CLASS, None
        ) or win32gui.FindWindow(SINGLE_INSTANCE_WND_CLASS, None)
        if hwnd:
            try:
                pid = wt.DWORD(0)
                ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                if pid.value:
                    ctypes.windll.user32.AllowSetForegroundWindow(pid.value)
            except Exception:
                pass
            try:
                win32gui.PostMessage(hwnd, WM_WAKE_EXISTING, 0, 0)
            except Exception:
                pass

    def start_listener(self, on_wake: callable) -> None:
        self._on_wake = on_wake
        if self._thread is not None:
            return
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()
        self._ready.wait(timeout=2.0)

    def _run(self) -> None:
        hinst = win32api.GetModuleHandle(None)
        try:
            wc = win32gui.WNDCLASS()
            wc.hInstance = hinst
            wc.lpszClassName = SINGLE_INSTANCE_WND_CLASS
            wc.lpfnWndProc = self._wnd_proc
            try:
                self._cls_atom = win32gui.RegisterClass(wc)
            except Exception:
                self._cls_atom = SINGLE_INSTANCE_WND_CLASS
            self._hwnd = win32gui.CreateWindow(
                self._cls_atom,
                SINGLE_INSTANCE_WND_CLASS,
                0,
                0,
                0,
                0,
                0,
                win32con.HWND_MESSAGE,
                0,
                hinst,
                None,
            )
        except Exception:
            self._ready.set()
            return
        self._ready.set()
        try:
            win32gui.PumpMessages()
        except Exception:
            pass
        self._cleanup_window(hinst)

    def _wnd_proc(self, hwnd: int, msg: int, wparam: int, lparam: int) -> int:
        if msg == WM_WAKE_EXISTING:
            if self._on_wake is not None:
                try:
                    self._on_wake()
                except Exception:
                    pass
            return 0
        if msg == win32con.WM_CLOSE:
            win32gui.DestroyWindow(hwnd)
            return 0
        if msg == win32con.WM_DESTROY:
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    def _cleanup_window(self, hinst: int) -> None:
        if self._hwnd:
            try:
                win32gui.DestroyWindow(self._hwnd)
            except Exception:
                pass
            self._hwnd = None
        if self._cls_atom:
            try:
                win32gui.UnregisterClass(self._cls_atom, hinst)
            except Exception:
                pass
            self._cls_atom = None

    def release(self) -> None:
        if self._hwnd:
            try:
                win32gui.PostMessage(self._hwnd, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass
        if self._thread is not None and self._thread.is_alive():
            self._thread.join(timeout=1.5)
        self._thread = None
        if self._mutex:
            try:
                ctypes.windll.kernel32.CloseHandle(self._mutex)
            except Exception:
                pass
            self._mutex = None


class Win32TrayIcon:
    """基于 Win32 Shell_NotifyIcon 的系统托盘图标（零额外依赖）。"""

    WM_TRAY = win32con.WM_USER + 20
    CMD_RESTORE = 1001
    CMD_APPLY = 1002
    CMD_EXIT = 1003

    def __init__(
        self,
        tooltip: str,
        on_restore: callable,
        on_apply: callable,
        on_exit: callable,
    ) -> None:
        self.tooltip = tooltip
        self.on_restore = on_restore
        self.on_apply = on_apply
        self.on_exit = on_exit
        self.active = False
        self._hwnd: int | None = None
        self._hicon: int | None = None
        self._cls_atom = None
        self._ico_path: Path | None = None
        self._ico_is_temp: bool = False
        self._taskbar_created_msg = win32gui.RegisterWindowMessage("TaskbarCreated")
        self._thread: threading.Thread | None = None
        self._ready = threading.Event()

    def start(self) -> bool:
        if self._thread is not None:
            return self.active
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()
        self._ready.wait(timeout=2.0)
        return self.active

    def _run(self) -> None:
        hinst = win32api.GetModuleHandle(None)
        cls_name = f"FlClashAppProxyTray_{os.getpid()}"
        try:
            bundled_ico = resolve_app_ico_path()
            if bundled_ico is not None:
                self._ico_path = bundled_ico
                self._ico_is_temp = False
            else:
                self._ico_path = Path(tempfile.gettempdir()) / f"flclash_proxy_tray_{os.getpid()}.ico"
                self._ico_is_temp = True
                create_app_badge_icon(64).save(
                    self._ico_path, format="ICO", sizes=[(16, 16), (24, 24), (32, 32), (48, 48)]
                )
            self._hicon = win32gui.LoadImage(
                0,
                str(self._ico_path),
                win32con.IMAGE_ICON,
                0,
                0,
                win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE,
            )

            wc = win32gui.WNDCLASS()
            wc.hInstance = hinst
            wc.lpszClassName = cls_name
            wc.lpfnWndProc = self._wnd_proc
            self._cls_atom = win32gui.RegisterClass(wc)
            self._hwnd = win32gui.CreateWindow(
                self._cls_atom, cls_name, 0, 0, 0, 0, 0, 0, 0, hinst, None
            )
            self._add_icon()
        except Exception:
            self.active = False
            self._ready.set()
            self._cleanup(hinst)
            return

        self._ready.set()
        try:
            win32gui.PumpMessages()
        except Exception:
            pass
        self._cleanup(hinst)

    def _add_icon(self) -> None:
        if not self._hwnd or not self._hicon:
            return
        flags = win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP
        win32gui.Shell_NotifyIcon(
            win32gui.NIM_ADD, (self._hwnd, 1, flags, self.WM_TRAY, self._hicon, self.tooltip[:127])
        )
        self.active = True

    def show_balloon(self, title: str, msg: str) -> None:
        if not self.active or not self._hwnd or not self._hicon:
            return
        try:
            flags = win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP | win32gui.NIF_INFO
            win32gui.Shell_NotifyIcon(
                win32gui.NIM_MODIFY,
                (
                    self._hwnd,
                    1,
                    flags,
                    self.WM_TRAY,
                    self._hicon,
                    self.tooltip[:127],
                    msg[:255],
                    3000,
                    title[:63],
                    win32gui.NIIF_INFO,
                ),
            )
        except Exception:
            pass

    def _wnd_proc(self, hwnd: int, msg: int, wparam: int, lparam: int) -> int:
        if msg == self._taskbar_created_msg:
            try:
                self._add_icon()
            except Exception:
                pass
            return 0
        if msg == self.WM_TRAY:
            if lparam in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
                self.on_restore()
            elif lparam == win32con.WM_RBUTTONUP:
                self._show_menu(hwnd)
            return 0
        if msg == win32con.WM_COMMAND:
            cmd = win32api.LOWORD(wparam)
            if cmd == self.CMD_RESTORE:
                self.on_restore()
            elif cmd == self.CMD_APPLY:
                self.on_apply()
            elif cmd == self.CMD_EXIT:
                self.on_exit()
            return 0
        if msg == win32con.WM_DESTROY:
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    def _show_menu(self, hwnd: int) -> None:
        menu = win32gui.CreatePopupMenu()
        win32gui.AppendMenu(menu, win32con.MF_STRING, self.CMD_RESTORE, "显示主窗口")
        win32gui.SetMenuDefaultItem(menu, self.CMD_RESTORE, False)
        win32gui.AppendMenu(menu, win32con.MF_STRING, self.CMD_APPLY, "立即热更新到 FlClash")
        win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(menu, win32con.MF_STRING, self.CMD_EXIT, "退出")
        pos = win32gui.GetCursorPos()
        win32gui.SetForegroundWindow(hwnd)
        win32gui.TrackPopupMenu(
            menu,
            win32con.TPM_LEFTALIGN | win32con.TPM_BOTTOMALIGN,
            pos[0],
            pos[1],
            0,
            hwnd,
            None,
        )
        win32gui.PostMessage(hwnd, win32con.WM_NULL, 0, 0)
        win32gui.DestroyMenu(menu)

    def stop(self) -> None:
        if self._hwnd:
            try:
                win32gui.PostMessage(self._hwnd, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass
        if self._thread is not None and self._thread.is_alive():
            self._thread.join(timeout=2.0)
        self._thread = None

    def _cleanup(self, hinst: int) -> None:
        self.active = False
        if self._hwnd:
            try:
                win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, (self._hwnd, 1))
            except Exception:
                pass
            try:
                win32gui.DestroyWindow(self._hwnd)
            except Exception:
                pass
            self._hwnd = None
        if self._hicon:
            try:
                win32gui.DestroyIcon(self._hicon)
            except Exception:
                pass
            self._hicon = None
        if self._cls_atom:
            try:
                win32gui.UnregisterClass(self._cls_atom, hinst)
            except Exception:
                pass
            self._cls_atom = None
        if self._ico_path and self._ico_is_temp:
            try:
                self._ico_path.unlink(missing_ok=True)
            except Exception:
                pass


def extract_exe_icon(exe_path: str, size: int = 20) -> Image.Image | None:
    """从 Windows .exe 提取高质量 RGBA 图标。"""
    if not exe_path or not os.path.isfile(exe_path):
        return None
    large: list[int] = []
    small: list[int] = []
    try:
        large, small = win32gui.ExtractIconEx(exe_path, 0)
    except Exception:
        return None

    hicon = large[0] if large else (small[0] if small else None)
    if not hicon:
        return None

    ico_x = win32api.GetSystemMetrics(win32con.SM_CXICON if large else win32con.SM_CXSMICON)
    ico_y = win32api.GetSystemMetrics(win32con.SM_CYICON if large else win32con.SM_CYSMICON)
    screen_dc = win32gui.GetDC(0)
    try:
        hdc = win32ui.CreateDCFromHandle(screen_dc)
        hbmp = win32ui.CreateBitmap()
        hbmp.CreateCompatibleBitmap(hdc, ico_x, ico_y)
        hdc_mem = hdc.CreateCompatibleDC()
        old_bmp = hdc_mem.SelectObject(hbmp)
        win32gui.DrawIconEx(
            hdc_mem.GetSafeHdc(), 0, 0, hicon, ico_x, ico_y, 0, None, win32con.DI_NORMAL
        )
        bmpinfo = hbmp.GetInfo()
        bmpstr = hbmp.GetBitmapBits(True)
        img = Image.frombuffer(
            "RGBA",
            (bmpinfo["bmWidth"], bmpinfo["bmHeight"]),
            bmpstr,
            "raw",
            "BGRA",
            0,
            1,
        ).copy()

        # 兼容部分旧版图标无 Alpha 通道的情况: 通过 DI_MASK 还原透明区域
        if img.getchannel("A").getextrema() == (0, 0):
            hbmp_mask = win32ui.CreateBitmap()
            hbmp_mask.CreateCompatibleBitmap(hdc, ico_x, ico_y)
            hdc_mem.SelectObject(hbmp_mask)
            hdc_mem.FillSolidRect((0, 0, ico_x, ico_y), 0xFFFFFF)
            win32gui.DrawIconEx(
                hdc_mem.GetSafeHdc(),
                0,
                0,
                hicon,
                ico_x,
                ico_y,
                0,
                None,
                win32con.DI_MASK,
            )
            mask_str = hbmp_mask.GetBitmapBits(True)
            mask_img = Image.frombuffer(
                "RGBA", (ico_x, ico_y), mask_str, "raw", "BGRA", 0, 1
            ).convert("L")
            img.putalpha(ImageOps.invert(mask_img))
            win32gui.DeleteObject(hbmp_mask.GetHandle())

        hdc_mem.SelectObject(old_bmp)
        win32gui.DeleteObject(hbmp.GetHandle())
        hdc_mem.DeleteDC()
        return img.resize((size, size), Image.Resampling.LANCZOS)
    except Exception:
        return None
    finally:
        win32gui.ReleaseDC(0, screen_dc)
        for h in large + small:
            try:
                win32gui.DestroyIcon(h)
            except Exception:
                pass


class IconCache:
    """管理应用图标、复选框与复合列表图标的缓存。"""

    def __init__(self, icon_size: int = 20) -> None:
        self.icon_size = icon_size
        self._raw_icons: dict[str, Image.Image] = {}
        self._fallback_cache: dict[str, Image.Image] = {}
        self._tk_small: dict[str, ImageTk.PhotoImage] = {}
        self._tk_row: dict[tuple[str, str, bool], ImageTk.PhotoImage] = {}
        self._checkbox_imgs: dict[tuple[str, bool], Image.Image] = {}

    def get_checkbox_img(self, theme_name: str, checked: bool) -> Image.Image:
        cache_key = (theme_name, checked)
        if cache_key in self._checkbox_imgs:
            return self._checkbox_imgs[cache_key]

        pal = THEMES[theme_name]
        s = max(18, min(24, self.icon_size - 2))
        # 超采样 4x 绘制再缩小，确保 100%/125%/150% 缩放下圆角与对勾边缘锐利无锯齿
        scale = 4
        S = s * scale
        r = max(12, int(S * 0.28))
        img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        if checked:
            draw.rounded_rectangle([2, 2, S - 3, S - 3], radius=r, fill=pal["accent"])
            draw.line(
                [(S * 0.25, S * 0.52), (S * 0.43, S * 0.70), (S * 0.76, S * 0.30)],
                fill="#FFFFFF",
                width=max(7, int(S * 0.11)),
                joint="curve",
            )
        else:
            draw.rounded_rectangle(
                [3, 3, S - 4, S - 4],
                radius=r,
                fill=pal["input_bg"],
                outline=pal["muted"],
                width=max(5, int(S * 0.085)),
            )
        out = img.resize((s, s), Image.Resampling.LANCZOS)
        self._checkbox_imgs[cache_key] = out
        return out

    def get_fallback_icon(self, label: str) -> Image.Image:
        ch = (label.strip()[:1] or "A").upper()
        if ch in self._fallback_cache:
            return self._fallback_cache[ch]
        colors = [
            "#4F8CFF",
            "#7C5CFF",
            "#2EC27E",
            "#E67E22",
            "#E0569C",
            "#00A8B5",
        ]
        bg = colors[ord(ch) % len(colors)]
        s = self.icon_size * 2
        img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        draw.rounded_rectangle([0, 0, s - 1, s - 1], radius=10, fill=bg)
        try:
            font = ImageFont.truetype("msyh.ttc", int(s * 0.52))
        except Exception:
            font = ImageFont.load_default()
        bbox = draw.textbbox((0, 0), ch, font=font)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        draw.text(
            ((s - tw) / 2 - bbox[0], (s - th) / 2 - bbox[1]),
            ch,
            fill="#FFFFFF",
            font=font,
        )
        out = img.resize((self.icon_size, self.icon_size), Image.Resampling.LANCZOS)
        self._fallback_cache[ch] = out
        return out

    def load_icon_for_entry(self, entry: AppEntry) -> bool:
        if entry.key in self._raw_icons:
            return False
        if not entry.exe_path:
            return False
        img = extract_exe_icon(entry.exe_path, size=self.icon_size)
        if img is not None:
            self._raw_icons[entry.key] = img
            # 清除旧组合缓存以便刷新显示真实图标
            self._tk_small.pop(entry.key, None)
            for k in [k for k in self._tk_row if k[1] == entry.key]:
                self._tk_row.pop(k, None)
            return True
        return False

    def get_app_pil(self, entry: AppEntry) -> Image.Image:
        return self._raw_icons.get(entry.key) or self.get_fallback_icon(entry.display_name)

    def get_small_tk(self, entry: AppEntry) -> ImageTk.PhotoImage:
        if entry.key not in self._tk_small:
            pil_img = self.get_app_pil(entry).resize((18, 18), Image.Resampling.LANCZOS)
            self._tk_small[entry.key] = ImageTk.PhotoImage(pil_img)
        return self._tk_small[entry.key]

    def get_row_tk(
        self, theme_name: str, entry: AppEntry, checked: bool
    ) -> ImageTk.PhotoImage:
        cache_key = (theme_name, entry.key, checked)
        if cache_key in self._tk_row:
            return self._tk_row[cache_key]
        cb = self.get_checkbox_img(theme_name, checked)
        app_img = self.get_app_pil(entry)
        bar_w = 3
        bar_gap = 8
        gap = 8
        h = max(cb.height, app_img.height, 26)
        w = bar_w + bar_gap + cb.width + gap + app_img.width
        comp = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        if checked:
            # 左侧细色条（4x 超采样圆角竖条），突出已勾选行且保持轻盈视觉
            bar_img = Image.new("RGBA", (bar_w * 4, (h - 2) * 4), (0, 0, 0, 0))
            ImageDraw.Draw(bar_img).rounded_rectangle(
                [0, 0, bar_w * 4 - 1, (h - 2) * 4 - 1],
                radius=bar_w * 2,
                fill=THEMES[theme_name]["accent"],
            )
            bar_small = bar_img.resize((bar_w, h - 2), Image.Resampling.LANCZOS)
            comp.paste(bar_small, (0, 1), bar_small)
        comp.paste(cb, (bar_w + bar_gap, (h - cb.height) // 2), cb)
        comp.paste(app_img, (bar_w + bar_gap + cb.width + gap, (h - app_img.height) // 2), app_img)
        tk_img = ImageTk.PhotoImage(comp)
        self._tk_row[cache_key] = tk_img
        return tk_img


# --- 现代 UI 基础组件（纯界面层：抗锯齿圆角按钮 / 语义徽标 / 自定义细滚动条 / 分段控件 / Tooltip） ---

_RRECT_CACHE: dict[tuple, ImageTk.PhotoImage] = {}


def _get_rrect_photo(
    w: int,
    h: int,
    radius: int,
    fill: str | None,
    outline: str | None,
    outline_w: int = 1,
) -> ImageTk.PhotoImage:
    w = max(2, int(w))
    h = max(2, int(h))
    r = max(0, min(int(radius), min(w, h) // 2))
    root_id = id(tk._default_root)
    key = (root_id, w, h, r, fill, outline, outline_w)
    cached = _RRECT_CACHE.get(key)
    if cached is not None:
        return cached
    scale = 4
    sw, sh, sr = w * scale, h * scale, r * scale
    img = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    pad = max(1, (outline_w * scale) // 2) if outline else 0
    draw.rounded_rectangle(
        [pad, pad, sw - 1 - pad, sh - 1 - pad],
        radius=max(0, sr - pad),
        fill=fill,
        outline=outline,
        width=outline_w * scale if outline else 0,
    )
    photo = ImageTk.PhotoImage(img.resize((w, h), Image.Resampling.LANCZOS))
    if len(_RRECT_CACHE) > 512:
        _RRECT_CACHE.clear()
    _RRECT_CACHE[key] = photo
    return photo


class RoundedButton(tk.Canvas):
    """统一风格抗锯齿圆角按钮，支持 primary / secondary / ghost / danger / subtle 变体与四态反馈。"""

    def __init__(
        self,
        parent: tk.Widget,
        text: str = "",
        command: callable | None = None,
        variant: str = "secondary",
        font: tuple = ("Microsoft YaHei UI", 9),
        height: int = 34,
        padx: int = 12,
        radius: int = 8,
        min_width: int = 0,
        expand_fill: bool = False,
    ) -> None:
        super().__init__(parent, highlightthickness=0, bd=0, cursor="hand2")
        self._text = text
        self._command = command
        self._variant = variant
        self._font = font
        self._height = height
        self._padx = padx
        self._radius = radius
        self._min_width = min_width
        self._expand_fill = expand_fill
        self._state = tk.NORMAL
        self._hovered = False
        self._pressed = False
        self._pal = THEMES["dark"]
        self._parent_bg = self._pal["surface"]
        self._bg_photo: ImageTk.PhotoImage | None = None
        self._font_obj = tkfont.Font(font=self._font)

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Configure>", lambda _e: self._redraw())
        self._sync_size()

    def _sync_size(self) -> None:
        tw = self._font_obj.measure(self._text) if self._text else 0
        th = self._font_obj.metrics("linespace")
        h = max(self._height, th + 10)
        w = max(self._min_width, tw + self._padx * 2)
        if not self._expand_fill:
            super().configure(width=w, height=h)
        else:
            # 显式设为紧凑请求宽度，避免 tk.Canvas 默认 378px 把右栏撑宽
            super().configure(width=max(96, min(w, 145)), height=h)

    def apply_palette(self, pal: dict, parent_bg: str | None = None) -> None:
        self._pal = pal
        self._parent_bg = parent_bg or pal["surface"]
        super().configure(bg=self._parent_bg)
        self._redraw()

    def configure(self, cnf=None, **kw):  # type: ignore[override]
        need_redraw = False
        need_resize = False
        if "text" in kw:
            self._text = kw.pop("text")
            need_resize = True
            need_redraw = True
        if "state" in kw:
            self._state = kw.pop("state")
            self._hovered = False
            self._pressed = False
            super().configure(cursor="" if self._state == tk.DISABLED else "hand2")
            need_redraw = True
        if "variant" in kw:
            self._variant = kw.pop("variant")
            need_redraw = True
        if "command" in kw:
            self._command = kw.pop("command")
        if "font" in kw:
            self._font = kw.pop("font")
            self._font_obj = tkfont.Font(font=self._font)
            need_resize = True
            need_redraw = True
        if kw or cnf:
            super().configure(cnf, **kw)
        if need_resize:
            self._sync_size()
        if need_redraw:
            self._redraw()

    config = configure

    def _resolve_colors(self) -> tuple[str | None, str | None, str]:
        p = self._pal
        disabled = self._state == tk.DISABLED
        if self._variant == "primary":
            if disabled:
                return p["pill_bg"], p["border"], p["muted"]
            if self._pressed:
                return p["accent_pressed"], None, p["accent_text"]
            if self._hovered:
                return p["accent_hover"], None, p["accent_text"]
            return p["accent"], None, p["accent_text"]
        if self._variant == "danger":
            if disabled:
                return p["surface_alt"], p["border"], p["muted"]
            if self._pressed:
                return p["danger"], None, "#FFFFFF"
            if self._hovered:
                return p["danger_bg"], p["danger"], p["danger"]
            return p["surface_alt"], p["border"], p["danger"]
        if self._variant == "ghost":
            if disabled:
                return None, p["ghost_border"], p["muted"]
            if self._pressed:
                return p["surface_active"], p["border"], p["text"]
            if self._hovered:
                return p["surface_hover"], p["border"], p["text"]
            return None, p["ghost_border"], p["text_secondary"]
        if self._variant == "subtle":
            if disabled:
                return None, None, p["muted"]
            if self._pressed:
                return p["surface_active"], None, p["text"]
            if self._hovered:
                return p["surface_hover"], None, p["text"]
            return p["surface_alt"], p["border"], p["text_secondary"]
        # secondary (default)
        if disabled:
            return p["surface_alt"], p["border"], p["muted"]
        if self._pressed:
            return p["surface_active"], p["border"], p["text"]
        if self._hovered:
            return p["surface_hover"], p["border"], p["text"]
        return p["surface_alt"], p["border"], p["text"]

    def _redraw(self) -> None:
        w = self.winfo_width()
        h = self.winfo_height()
        if w <= 2:
            w = int(self.cget("width"))
        if h <= 2:
            h = int(self.cget("height"))
        self.delete("all")
        fill, outline, fg = self._resolve_colors()
        if fill or outline:
            self._bg_photo = _get_rrect_photo(w, h, self._radius, fill, outline, 1)
            self.create_image(0, 0, image=self._bg_photo, anchor="nw")
        if self._text:
            self.create_text(
                w / 2.0,
                h / 2.0,
                text=self._text,
                fill=fg,
                font=self._font,
                anchor="center",
            )

    def _on_enter(self, _e: tk.Event) -> None:
        if self._state != tk.DISABLED:
            self._hovered = True
            self._redraw()

    def _on_leave(self, _e: tk.Event) -> None:
        self._hovered = False
        self._pressed = False
        self._redraw()

    def _on_press(self, _e: tk.Event) -> None:
        if self._state != tk.DISABLED:
            self._pressed = True
            self._redraw()

    def _on_release(self, event: tk.Event) -> None:
        was_pressed = self._pressed
        self._pressed = False
        self._redraw()
        if (
            was_pressed
            and self._state != tk.DISABLED
            and self._command is not None
            and 0 <= event.x <= self.winfo_width()
            and 0 <= event.y <= self.winfo_height()
        ):
            self._command()


class StatusPill(tk.Canvas):
    """语义化胶囊状态徽标：带小圆点指示器、抗锯齿圆角底板与悬停反馈。"""

    def __init__(
        self,
        parent: tk.Widget,
        text: str,
        command: callable,
        font: tuple = ("Microsoft YaHei UI", 8, "bold"),
        height: int = 24,
    ) -> None:
        super().__init__(parent, highlightthickness=0, bd=0, cursor="hand2")
        self._text = text
        self._level = "neutral"
        self._command = command
        self._font = font
        self._height = height
        self._font_obj = tkfont.Font(font=self._font)
        self._pal = THEMES["dark"]
        self._parent_bg = self._pal["surface_alt"]
        self._hovered = False
        self._bg_photo: ImageTk.PhotoImage | None = None

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonRelease-1>", lambda _e: self._command())
        self.bind("<Configure>", lambda _e: self._redraw())
        self._sync_size()

    def _sync_size(self) -> None:
        tw = self._font_obj.measure(self._text)
        th = self._font_obj.metrics("linespace")
        h = max(self._height, th + 8)
        # 左侧留出 10px 边距 + 6px 圆点 + 6px 间距，右侧 10px 边距
        w = tw + 32
        super().configure(width=w, height=h)

    def set_status(self, text: str, level: str, pal: dict, parent_bg: str) -> None:
        self._text = text
        self._level = level
        self._pal = pal
        self._parent_bg = parent_bg
        super().configure(bg=parent_bg)
        self._sync_size()
        self._redraw()

    def _resolve_colors(self) -> tuple[str, str, str]:
        p = self._pal
        mapping = {
            "ok": (p["success_bg"], p["success"], p["success"]),
            "info": (p["info_bg"], p["info"], p["info"]),
            "warn": (p["warning_bg"], p["warning"], p["warning"]),
            "err": (p["danger_bg"], p["danger"], p["danger"]),
            "neutral": (p["neutral_bg"], p["neutral"], p["border"]),
            "muted": (p["neutral_bg"], p["muted"], p["border"]),
        }
        bg, fg, border = mapping.get(self._level, (p["neutral_bg"], p["muted"], p["border"]))
        return bg, fg, border

    def _redraw(self) -> None:
        w = self.winfo_width()
        h = self.winfo_height()
        if w <= 2:
            w = int(self.cget("width"))
        if h <= 2:
            h = int(self.cget("height"))
        self.delete("all")
        bg, fg, border = self._resolve_colors()
        outline = fg if self._hovered else border
        self._bg_photo = _get_rrect_photo(w, h, h // 2, bg, outline, 1)
        self.create_image(0, 0, image=self._bg_photo, anchor="nw")
        dot_r = 3.2
        cx = 12.0
        cy = h / 2.0
        self.create_oval(
            cx - dot_r, cy - dot_r, cx + dot_r, cy + dot_r, fill=fg, outline=""
        )
        self.create_text(
            21.0,
            cy,
            text=self._text,
            fill=fg,
            font=self._font,
            anchor="w",
        )

    def _on_enter(self, _e: tk.Event) -> None:
        self._hovered = True
        self._redraw()

    def _on_leave(self, _e: tk.Event) -> None:
        self._hovered = False
        self._redraw()


class ThinScrollbar(tk.Canvas):
    """细窄圆角自定义滚动条：无方块箭头，常态细条、悬停/拖拽自动加粗。"""

    def __init__(
        self,
        parent: tk.Widget,
        command: callable,
        dpi_scale: float = 1.0,
    ) -> None:
        self._track_w = max(12, int(12 * min(dpi_scale, 1.5)))
        self._thin_w = max(5, int(5 * min(dpi_scale, 1.5)))
        self._thick_w = max(8, int(8 * min(dpi_scale, 1.5)))
        super().__init__(
            parent,
            width=self._track_w,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self._command = command
        self._first = 0.0
        self._last = 1.0
        self._hovered = False
        self._dragging = False
        self._drag_offset = 0.0
        self._thumb_bg = THEMES["dark"]["scroll_thumb"]
        self._thumb_hover = THEMES["dark"]["scroll_hover"]
        self._track_bg = THEMES["dark"]["scroll_bg"]

        self.bind("<Configure>", lambda _e: self._redraw())
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<B1-Motion>", self._on_motion)
        self.bind("<ButtonRelease-1>", self._on_release)

    def apply_palette(self, pal: dict, track_bg: str | None = None) -> None:
        self._track_bg = track_bg or pal["scroll_bg"]
        self._thumb_bg = pal["scroll_thumb"]
        self._thumb_hover = pal["scroll_hover"]
        super().configure(bg=self._track_bg)
        self._redraw()

    def set(self, first: str | float, last: str | float) -> None:
        try:
            self._first = max(0.0, min(1.0, float(first)))
            self._last = max(0.0, min(1.0, float(last)))
        except Exception:
            return
        self._redraw()

    def _thumb_coords(self) -> tuple[float, float, float]:
        h = max(1, self.winfo_height())
        pad = 4.0
        usable = max(1.0, h - pad * 2)
        min_thumb = 28.0
        span = max(0.0, self._last - self._first)
        thumb_h = max(min_thumb, span * usable)
        max_top = max(0.0, usable - thumb_h)
        ratio = self._first / max(1e-6, 1.0 - span) if span < 1.0 else 0.0
        y1 = pad + ratio * max_top
        y2 = y1 + thumb_h
        return y1, y2, usable

    def _redraw(self) -> None:
        self.delete("all")
        if self._first <= 0.001 and self._last >= 0.999:
            return
        w = max(self._track_w, self.winfo_width())
        y1, y2, _ = self._thumb_coords()
        bar_w = self._thick_w if (self._hovered or self._dragging) else self._thin_w
        color = self._thumb_hover if (self._hovered or self._dragging) else self._thumb_bg
        cx = w / 2.0
        cap_pad = bar_w / 2.0
        if y2 - y1 <= bar_w:
            self.create_oval(
                cx - cap_pad, y1, cx + cap_pad, y1 + bar_w, fill=color, outline=""
            )
        else:
            self.create_line(
                cx,
                y1 + cap_pad,
                cx,
                y2 - cap_pad,
                fill=color,
                width=bar_w,
                capstyle=tk.ROUND,
            )

    def _on_enter(self, _e: tk.Event) -> None:
        self._hovered = True
        self._redraw()

    def _on_leave(self, _e: tk.Event) -> None:
        self._hovered = False
        if not self._dragging:
            self._redraw()

    def _on_press(self, event: tk.Event) -> None:
        if self._first <= 0.001 and self._last >= 0.999:
            return
        y1, y2, usable = self._thumb_coords()
        if y1 <= event.y <= y2:
            self._dragging = True
            self._drag_offset = event.y - y1
        else:
            # 点击轨道直接跳转到对应位置
            thumb_h = y2 - y1
            target_y = max(4.0, min(4.0 + usable - thumb_h, event.y - thumb_h / 2.0))
            frac = (target_y - 4.0) / max(1.0, usable - thumb_h)
            span = self._last - self._first
            self._command("moveto", frac * max(0.0, 1.0 - span))
            self._dragging = True
            self._drag_offset = thumb_h / 2.0
        self._redraw()

    def _on_motion(self, event: tk.Event) -> None:
        if not self._dragging:
            return
        y1, y2, usable = self._thumb_coords()
        thumb_h = y2 - y1
        denom = max(1.0, usable - thumb_h)
        target_top = max(0.0, min(denom, event.y - 4.0 - self._drag_offset))
        span = self._last - self._first
        self._command("moveto", (target_top / denom) * max(0.0, 1.0 - span))

    def _on_release(self, _e: tk.Event) -> None:
        self._dragging = False
        self._redraw()


class SegmentedTabs(tk.Frame):
    """分段控件风格筛选栏：统一圆角凹槽、清晰选中态与独立计数小徽标。"""

    def __init__(
        self,
        parent: tk.Widget,
        items: list[tuple[str, str]],
        on_select: callable,
        font: tuple = ("Microsoft YaHei UI", 9),
        badge_font: tuple = ("Microsoft YaHei UI", 8, "bold"),
        height: int = 34,
    ) -> None:
        super().__init__(parent, padx=3, pady=3, highlightthickness=1)
        self._items = items
        self._on_select = on_select
        self._font = font
        self._badge_font = badge_font
        self._font_obj = tkfont.Font(font=font)
        self._badge_font_obj = tkfont.Font(font=badge_font)
        self._height = max(28, height - 6)
        self._active_key = items[0][0] if items else ""
        self._counts: dict[str, int] = {k: 0 for k, _ in items}
        self._hovered_key: str | None = None
        self._pal = THEMES["dark"]
        self._canvases: dict[str, tk.Canvas] = {}
        self._photos: dict[str, list[ImageTk.PhotoImage]] = {}

        for idx, (key, _label) in enumerate(items):
            c = tk.Canvas(self, highlightthickness=0, bd=0, cursor="hand2")
            c.pack(side=tk.LEFT, padx=(0 if idx == 0 else 2, 0))
            c.bind("<Enter>", lambda _e, k=key: self._set_hover(k))
            c.bind("<Leave>", lambda _e, k=key: self._clear_hover(k))
            c.bind("<ButtonRelease-1>", lambda _e, k=key: self._on_select(k))
            self._canvases[key] = c

    def _set_hover(self, key: str) -> None:
        self._hovered_key = key
        self._redraw_one(key)

    def _clear_hover(self, key: str) -> None:
        if self._hovered_key == key:
            self._hovered_key = None
        self._redraw_one(key)

    def update_state(self, active_key: str, counts: dict[str, int], pal: dict) -> None:
        self._active_key = active_key
        self._counts = counts
        self._pal = pal
        self.configure(bg=pal["surface_alt"], highlightbackground=pal["border"])
        for key, _label in self._items:
            self._redraw_one(key)

    def _redraw_one(self, key: str) -> None:
        p = self._pal
        c = self._canvases[key]
        label = dict(self._items)[key]
        cnt_txt = str(self._counts.get(key, 0))
        active = key == self._active_key
        hovered = key == self._hovered_key

        lbl_w = self._font_obj.measure(label)
        cnt_w = self._badge_font_obj.measure(cnt_txt)
        badge_w = max(20, cnt_w + 10)
        badge_h = max(16, self._badge_font_obj.metrics("linespace") + 2)
        h = max(self._height, self._font_obj.metrics("linespace") + 10)
        pad_x = 10
        gap = 6
        w = pad_x + lbl_w + gap + badge_w + pad_x

        c.configure(width=w, height=h, bg=p["surface_alt"])
        c.delete("all")
        photos: list[ImageTk.PhotoImage] = []

        if active:
            seg_bg = _get_rrect_photo(w, h, 7, p["pill_active_bg"], None, 0)
            photos.append(seg_bg)
            c.create_image(0, 0, image=seg_bg, anchor="nw")
            fg = p["pill_active_fg"]
            b_fill = p["badge_active_bg"]
            b_fg = "#FFFFFF"
        else:
            if hovered:
                seg_bg = _get_rrect_photo(w, h, 7, p["surface_hover"], None, 0)
                photos.append(seg_bg)
                c.create_image(0, 0, image=seg_bg, anchor="nw")
            fg = p["text"] if hovered else p["text_secondary"]
            b_fill = p["badge_bg"]
            b_fg = p["text_secondary"]

        cy = h / 2.0
        c.create_text(
            pad_x,
            cy,
            text=label,
            fill=fg,
            font=(self._font[0], self._font[1], "bold") if active else self._font,
            anchor="w",
        )

        bx = pad_x + lbl_w + gap
        by = (h - badge_h) / 2.0
        b_photo = _get_rrect_photo(badge_w, badge_h, badge_h // 2, b_fill, None, 0)
        photos.append(b_photo)
        c.create_image(bx, by, image=b_photo, anchor="nw")
        c.create_text(
            bx + badge_w / 2.0,
            cy,
            text=cnt_txt,
            fill=b_fg,
            font=self._badge_font,
            anchor="center",
        )
        self._photos[key] = photos


class TreeTooltip:
    """表格行悬停浮动提示：解决长状态来源或路径被截断问题。"""

    def __init__(self, root: tk.Tk) -> None:
        self._root = root
        self._win: tk.Toplevel | None = None
        self._after_id: str | None = None
        self._last_key: str = ""

    def schedule(self, key: str, x_root: int, y_root: int, text: str, pal: dict) -> None:
        if key == self._last_key and self._win is not None:
            return
        self.hide()
        self._last_key = key
        self._after_id = self._root.after(
            360, lambda: self._show(x_root, y_root, text, pal)
        )

    def _show(self, x_root: int, y_root: int, text: str, pal: dict) -> None:
        self._after_id = None
        if not text:
            return
        try:
            win = tk.Toplevel(self._root)
            win.wm_overrideredirect(True)
            win.attributes("-topmost", True)
            win.configure(bg=pal["border"], padx=1, pady=1)
            box = tk.Frame(win, bg=pal["surface_alt"], padx=10, pady=7)
            box.pack()
            tk.Label(
                box,
                text=text,
                justify="left",
                bg=pal["surface_alt"],
                fg=pal["text"],
                font=("Microsoft YaHei UI", 8),
                wraplength=420,
            ).pack()
            win.update_idletasks()
            tw = win.winfo_reqwidth()
            th = win.winfo_reqheight()
            sw = self._root.winfo_screenwidth()
            sh = self._root.winfo_screenheight()
            tx = min(x_root + 14, sw - tw - 12)
            ty = y_root + 18
            if ty + th > sh - 12:
                ty = max(12, y_root - th - 12)
            win.wm_geometry(f"+{int(tx)}+{int(ty)}")
            self._win = win
        except Exception:
            self.hide()

    def hide(self) -> None:
        if self._after_id is not None:
            try:
                self._root.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        if self._win is not None:
            try:
                self._win.destroy()
            except Exception:
                pass
            self._win = None
        self._last_key = ""


# --- 辅助弹窗 ---


def _is_descendant(widget: tk.Misc | None, ancestor: tk.Misc) -> bool:
    """判断 widget 是否为 ancestor 本身或其子孙控件。"""
    cur = widget
    while cur is not None:
        if cur == ancestor:
            return True
        cur = getattr(cur, "master", None)
    return False


def _smooth_scroll_canvas(canvas: tk.Canvas, delta: int, px_per_notch: int = 48) -> str | None:
    """对启用 yscrollincrement=1 的 Canvas 执行像素级平滑滚轮滚动，并做边界防空滚保护。"""
    try:
        top, bottom = canvas.yview()
    except Exception:
        return None
    if top <= 0.0 and bottom >= 1.0:
        return "break"
    if delta == 0:
        return "break"
    # 兼容普通鼠标滚轮 (±120) 与高精度触控板 (较小 delta)
    step = int(round((-delta / 120.0) * px_per_notch))
    if step == 0:
        step = -12 if delta > 0 else 12
    if step < 0 and top <= 0.0:
        return "break"
    if step > 0 and bottom >= 1.0:
        return "break"
    canvas.yview_scroll(step, "units")
    return "break"


class SiblingExeDialog(tk.Toplevel):
    """查看并一键勾选同一安装目录下的其他 .exe（子进程/伴随程序）。"""

    def __init__(
        self,
        parent: tk.Tk,
        theme_name: str,
        target_entry: AppEntry,
        selected_keys: dict[str, str],
        on_confirm: callable,
    ) -> None:
        super().__init__(parent)
        self.pal = THEMES[theme_name]
        self.target_entry = target_entry
        self.on_confirm = on_confirm
        self.vars: dict[str, tuple[tk.BooleanVar, str, str]] = {}

        self.title(f"同目录进程扫描 - {target_entry.display_name}")
        self.geometry("560x440")
        self.minsize(460, 340)
        self.configure(bg=self.pal["bg"])
        self.transient(parent)
        self.grab_set()
        apply_dwm_dark_titlebar(self, theme_name == "dark")

        folder = Path(target_entry.exe_path).parent
        header = tk.Frame(self, bg=self.pal["surface"], padx=16, pady=12)
        header.pack(fill=tk.X)
        tk.Label(
            header,
            text=f"{target_entry.display_name} 的同目录可执行文件",
            font=("Microsoft YaHei UI", 11, "bold"),
            fg=self.pal["text"],
            bg=self.pal["surface"],
        ).pack(anchor="w")
        tk.Label(
            header,
            text=f"目录: {folder}",
            font=("Microsoft YaHei UI", 8),
            fg=self.pal["muted"],
            bg=self.pal["surface"],
        ).pack(anchor="w", pady=(2, 0))

        # 扫描目录（最多向下 3 层，可覆盖 resources\bin 等子进程目录）
        found_exes: dict[str, tuple[str, str]] = {}
        try:
            for root_dir, dirs, files in os.walk(folder):
                rel_depth = len(Path(root_dir).relative_to(folder).parts)
                if rel_depth >= 3:
                    dirs[:] = []
                for fname in files:
                    if not fname.lower().endswith(".exe"):
                        continue
                    low = fname.lower()
                    if any(bad in low for bad in ("unins", "uninstall")) or low in PROXY_SELF_EXES:
                        continue
                    if low not in found_exes:
                        found_exes[low] = (fname, os.path.join(root_dir, fname))
        except Exception:
            pass

        body = tk.Frame(self, bg=self.pal["bg"], padx=14, pady=10)
        body.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(
            body,
            bg=self.pal["surface"],
            highlightthickness=1,
            highlightbackground=self.pal["border"],
            yscrollincrement=1,
        )
        sb = ThinScrollbar(body, command=canvas.yview)
        sb.apply_palette(self.pal, track_bg=self.pal["surface"])
        inner = tk.Frame(canvas, bg=self.pal["surface"], padx=8, pady=6)
        win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind(
            "<Configure>",
            lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.bind(
            "<Configure>",
            lambda e: canvas.itemconfigure(win_id, width=e.width),
        )
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.bind(
            "<MouseWheel>",
            lambda e: _smooth_scroll_canvas(canvas, e.delta, px_per_notch=42),
        )

        if not found_exes:
            tk.Label(
                inner,
                text="未在该目录下发现其他 .exe 文件",
                fg=self.pal["muted"],
                bg=self.pal["surface"],
                font=("Microsoft YaHei UI", 9),
            ).pack(pady=20)
        else:
            for low in sorted(found_exes):
                exe_name, full_p = found_exes[low]
                var = tk.BooleanVar(value=(low in selected_keys))
                self.vars[low] = (var, exe_name, full_p)
                cb = tk.Checkbutton(
                    inner,
                    text=f"  {exe_name}",
                    variable=var,
                    anchor="w",
                    font=("Microsoft YaHei UI", 9),
                    fg=self.pal["text"],
                    bg=self.pal["surface"],
                    activebackground=self.pal["surface"],
                    activeforeground=self.pal["text"],
                    selectcolor=self.pal["surface_alt"],
                )
                cb.pack(fill=tk.X, pady=2)

        footer = tk.Frame(self, bg=self.pal["bg"], padx=14, pady=12)
        footer.pack(fill=tk.X)
        tk.Label(
            footer,
            text="提示: 游戏启动器或 Electron 软件常有子进程",
            font=("Microsoft YaHei UI", 8),
            fg=self.pal["muted"],
            bg=self.pal["bg"],
        ).pack(side=tk.LEFT)

        tk.Button(
            footer,
            text="取消",
            command=self.destroy,
            bg=self.pal["pill_bg"],
            fg=self.pal["text"],
            relief=tk.FLAT,
            padx=14,
            pady=5,
            cursor="hand2",
            font=("Microsoft YaHei UI", 9),
        ).pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(
            footer,
            text="确认应用勾选",
            command=self._apply,
            bg=self.pal["accent"],
            fg=self.pal["accent_text"],
            relief=tk.FLAT,
            padx=14,
            pady=5,
            cursor="hand2",
            font=("Microsoft YaHei UI", 9, "bold"),
        ).pack(side=tk.RIGHT)

    def _apply(self) -> None:
        updates = {
            low: (var.get(), exe_name, full_p)
            for low, (var, exe_name, full_p) in self.vars.items()
        }
        self.on_confirm(updates)
        self.destroy()


class ApiSettingsDialog(tk.Toplevel):
    """配置主配置文件路径、历史记录管理与 Mihomo External Controller API 地址与密钥。"""

    def __init__(
        self,
        parent: tk.Tk,
        theme_name: str,
        api_url: str,
        secret: str,
        main_config_path: str,
        detected_controller: str,
        on_save: callable,
        geometry: str,
        on_resize_saved: callable,
        config_history: list[str] | None = None,
        hidden_config_paths: list[str] | None = None,
        on_history_changed: callable | None = None,
    ) -> None:
        super().__init__(parent)
        self.pal = THEMES[theme_name]
        self.on_save = on_save
        self.on_resize_saved = on_resize_saved
        self.on_history_changed = on_history_changed
        self.config_history: list[str] = list(config_history or [])
        self.hidden_config_paths: list[str] = list(hidden_config_paths or [])

        self.withdraw()
        self.title("FlClash 主配置与热更新 API 设置")
        self.resizable(True, True)
        self.configure(bg=self.pal["bg"])
        self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", self._close)

        card = tk.Frame(self, bg=self.pal["surface"], padx=18, pady=16)
        card.pack(fill=tk.BOTH, expand=True, padx=14, pady=14)
        btn_row = tk.Frame(card, bg=self.pal["surface"])
        btn_row.pack(fill=tk.X, side=tk.BOTTOM, pady=(12, 0))
        wrapped_labels = []

        tk.Label(
            card,
            text="主配置文件 (Main YAML)",
            font=("Microsoft YaHei UI", 11, "bold"),
            fg=self.pal["text"],
            bg=self.pal["surface"],
        ).pack(anchor="w")

        cfg_hint = (
            "留空则沿用默认 flclash-per-app.yaml。可点「自动识别」按 FlClash 当前运行结构匹配本地配置。"
            "手动指定主配置时，缺成对规则段标记将拒绝写入。"
        )
        cfg_hint_label = tk.Label(
            card,
            text=cfg_hint,
            wraplength=480,
            justify="left",
            font=("Microsoft YaHei UI", 8),
            fg=self.pal["muted"],
            bg=self.pal["surface"],
        )
        cfg_hint_label.pack(anchor="w", pady=(4, 8))
        wrapped_labels.append(cfg_hint_label)

        cfg_row = tk.Frame(card, bg=self.pal["surface"])
        cfg_row.pack(fill=tk.X, pady=(0, 8))
        self.config_var = tk.StringVar(value=main_config_path)
        self.config_entry = tk.Entry(
            cfg_row,
            textvariable=self.config_var,
            bg=self.pal["input_bg"],
            fg=self.pal["text"],
            insertbackground=self.pal["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=self.pal["border"],
            font=("Consolas", 9),
        )
        self.config_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)
        bind_text_context_menu(self.config_entry, lambda: self.pal)

        cfg_btn_row = tk.Frame(card, bg=self.pal["surface"])
        cfg_btn_row.pack(fill=tk.X, pady=(0, 6))
        tk.Button(
            cfg_btn_row,
            text="自动识别",
            command=self._auto_detect_config,
            bg=self.pal["accent"],
            fg=self.pal["accent_text"],
            relief=tk.FLAT,
            padx=12,
            pady=4,
            cursor="hand2",
            font=("Microsoft YaHei UI", 8, "bold"),
        ).pack(side=tk.LEFT)
        tk.Button(
            cfg_btn_row,
            text="浏览...",
            command=self._browse_config,
            bg=self.pal["pill_bg"],
            fg=self.pal["text"],
            relief=tk.FLAT,
            padx=12,
            pady=4,
            cursor="hand2",
            font=("Microsoft YaHei UI", 8),
        ).pack(side=tk.LEFT, padx=(8, 0))
        tk.Button(
            cfg_btn_row,
            text="恢复默认",
            command=lambda: self._set_config_path("", "已恢复为默认路径（留空）"),
            bg=self.pal["pill_bg"],
            fg=self.pal["text"],
            relief=tk.FLAT,
            padx=10,
            pady=4,
            cursor="hand2",
            font=("Microsoft YaHei UI", 8),
        ).pack(side=tk.LEFT, padx=(8, 0))

        self.detect_status_var = tk.StringVar(value="")
        self.detect_status_lbl = tk.Label(
            card,
            textvariable=self.detect_status_var,
            wraplength=480,
            justify="left",
            font=("Microsoft YaHei UI", 8),
            fg=self.pal["muted"],
            bg=self.pal["surface"],
        )
        self.detect_status_lbl.pack(anchor="w", pady=(0, 6))
        wrapped_labels.append(self.detect_status_lbl)

        tk.Label(
            card,
            text="历史 / 可选配置（点击选用，点 ✕ 移除记录，不删磁盘文件）：",
            font=("Microsoft YaHei UI", 8),
            fg=self.pal["text_secondary"],
            bg=self.pal["surface"],
        ).pack(anchor="w", pady=(0, 4))

        self.history_wrap = tk.Frame(
            card,
            bg=self.pal["input_bg"],
            highlightthickness=1,
            highlightbackground=self.pal["border"],
            height=138,
        )
        self.history_wrap.pack(fill=tk.X, pady=(0, 12))
        self.history_wrap.pack_propagate(False)

        self.history_canvas = tk.Canvas(
            self.history_wrap,
            bg=self.pal["input_bg"],
            highlightthickness=0,
            bd=0,
        )
        self.history_sb = ThinScrollbar(
            self.history_wrap, command=self.history_canvas.yview, dpi_scale=1.0
        )
        self.history_sb.apply_palette(self.pal)
        self.history_inner = tk.Frame(self.history_canvas, bg=self.pal["input_bg"])
        self.history_win_id = self.history_canvas.create_window(
            (0, 0), window=self.history_inner, anchor="nw"
        )
        self.history_canvas.configure(yscrollcommand=self.history_sb.set)
        self.history_sb.pack(side=tk.RIGHT, fill=tk.Y, padx=(2, 0))
        self.history_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.history_inner.bind(
            "<Configure>",
            lambda _e: self.history_canvas.configure(
                scrollregion=self.history_canvas.bbox("all") or (0, 0, 0, 0)
            ),
        )
        self.history_canvas.bind(
            "<Configure>",
            lambda e: self.history_canvas.itemconfigure(self.history_win_id, width=e.width),
        )
        self.history_canvas.bind(
            "<MouseWheel>",
            lambda e: _smooth_scroll_canvas(self.history_canvas, e.delta, px_per_notch=40),
        )

        tk.Label(
            card,
            text="外部控制器 (External Controller)",
            font=("Microsoft YaHei UI", 11, "bold"),
            fg=self.pal["text"],
            bg=self.pal["surface"],
        ).pack(anchor="w")

        hint = "用于勾选后一键热更新规则。可在 FlClash「设置 → 基本配置 → 外部控制」查看或开启（推荐填 127.0.0.1:9090）。"
        hint_label = tk.Label(
            card,
            text=hint,
            wraplength=480,
            justify="left",
            font=("Microsoft YaHei UI", 8),
            fg=self.pal["muted"],
            bg=self.pal["surface"],
        )
        hint_label.pack(anchor="w", pady=(4, 8))
        wrapped_labels.append(hint_label)

        tk.Label(
            card, text="API 地址:", font=("Microsoft YaHei UI", 9), fg=self.pal["text"], bg=self.pal["surface"]
        ).pack(anchor="w")
        self.url_var = tk.StringVar(value=api_url)
        url_entry = tk.Entry(
            card,
            textvariable=self.url_var,
            bg=self.pal["input_bg"],
            fg=self.pal["text"],
            insertbackground=self.pal["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=self.pal["border"],
            font=("Consolas", 10),
        )
        url_entry.pack(fill=tk.X, pady=(3, 10), ipady=4)
        bind_text_context_menu(url_entry, lambda: self.pal)

        tk.Label(
            card,
            text="Secret 密钥 (无密钥请留空):",
            font=("Microsoft YaHei UI", 9),
            fg=self.pal["text"],
            bg=self.pal["surface"],
        ).pack(anchor="w")
        self.secret_var = tk.StringVar(value=secret)
        sec_entry = tk.Entry(
            card,
            textvariable=self.secret_var,
            bg=self.pal["input_bg"],
            fg=self.pal["text"],
            insertbackground=self.pal["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=self.pal["border"],
            font=("Consolas", 10),
        )
        sec_entry.pack(fill=tk.X, pady=(3, 8), ipady=4)
        bind_text_context_menu(sec_entry, lambda: self.pal)

        if detected_controller:
            controller_label = tk.Label(
                card,
                text=f"当前 FlClash 检测到的控制器地址: {detected_controller}",
                wraplength=480,
                justify=tk.LEFT,
                font=("Microsoft YaHei UI", 8),
                fg=self.pal["accent"],
                bg=self.pal["surface"],
            )
            controller_label.pack(anchor="w", pady=(2, 0))
            wrapped_labels.append(controller_label)

        tk.Button(
            btn_row,
            text="取消",
            command=self._close,
            bg=self.pal["pill_bg"],
            fg=self.pal["text"],
            relief=tk.FLAT,
            padx=14,
            pady=5,
            cursor="hand2",
            font=("Microsoft YaHei UI", 9),
        ).pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(
            btn_row,
            text="保存并测试预检",
            command=self._save,
            bg=self.pal["accent"],
            fg=self.pal["accent_text"],
            relief=tk.FLAT,
            padx=14,
            pady=5,
            cursor="hand2",
            font=("Microsoft YaHei UI", 9, "bold"),
        ).pack(side=tk.RIGHT)

        self._render_history_list()

        self.update_idletasks()
        self.minsize(480, max(520, self.winfo_reqheight()))
        self.geometry(geometry)

        def wrap_to_card(event: tk.Event) -> None:
            for label in wrapped_labels:
                label.configure(wraplength=max(1, event.width - 36))

        card.bind("<Configure>", wrap_to_card)
        self.deiconify()
        apply_dwm_dark_titlebar(self, theme_name == "dark")
        self.grab_set()

    def _build_candidates(self) -> list[str]:
        items = discover_local_config_candidates(
            extra_history=self.config_history,
            hidden_paths=self.hidden_config_paths,
        )
        cur = self.config_var.get().strip() if hasattr(self, "config_var") else ""
        if cur:
            ck = _norm_path_key(cur)
            if ck and all(_norm_path_key(x) != ck for x in items):
                items.insert(0, cur)
        return [""] + items

    def _emit_history_changed(self) -> None:
        self._render_history_list()
        if self.on_history_changed is not None:
            self.on_history_changed(list(self.config_history), list(self.hidden_config_paths))

    def _remember_path(self, raw_path: str) -> None:
        s = (raw_path or "").strip()
        if not s:
            return
        k = _norm_path_key(s)
        self.config_history = [s] + [x for x in self.config_history if _norm_path_key(x) != k]
        self.hidden_config_paths = [
            x for x in self.hidden_config_paths if _norm_path_key(x) != k
        ]
        self.config_history = self.config_history[:20]

    def _set_config_path(self, raw_path: str, status_msg: str = "", ok: bool | None = None) -> None:
        self.config_var.set(raw_path)
        if raw_path.strip():
            self._remember_path(raw_path)
            self._emit_history_changed()
        if status_msg:
            color = (
                self.pal["success"]
                if ok is True
                else (self.pal["warning"] if ok is False else self.pal["muted"])
            )
            self.detect_status_lbl.configure(fg=color)
            self.detect_status_var.set(status_msg)

    def _remove_history_path(self, raw_path: str) -> None:
        s = (raw_path or "").strip()
        if not s:
            self.detect_status_lbl.configure(fg=self.pal["warning"])
            self.detect_status_var.set("当前路径为空，没有可移除的历史记录")
            return
        k = _norm_path_key(s)
        self.config_history = [x for x in self.config_history if _norm_path_key(x) != k]
        if all(_norm_path_key(x) != k for x in self.hidden_config_paths):
            self.hidden_config_paths.append(s)
        if _norm_path_key(self.config_var.get()) == k:
            self.config_var.set("")
        self._emit_history_changed()
        self.detect_status_lbl.configure(fg=self.pal["muted"])
        self.detect_status_var.set(f"已从历史列表中移除：{Path(s).name}（未删除磁盘文件）")

    def _render_history_list(self) -> None:
        for w in self.history_inner.winfo_children():
            w.destroy()
        p = self.pal
        items = [x for x in self._build_candidates() if x]
        if not items:
            tk.Label(
                self.history_inner,
                text="暂无可选历史配置，可点「自动识别」或「浏览...」添加",
                font=("Microsoft YaHei UI", 8),
                fg=p["muted"],
                bg=p["input_bg"],
                pady=18,
            ).pack(fill=tk.X)
            return

        cur_key = _norm_path_key(self.config_var.get())
        for path_str in items:
            is_cur = _norm_path_key(path_str) == cur_key
            row_bg = p["checked_row"] if is_cur else p["input_bg"]
            row = tk.Frame(self.history_inner, bg=row_bg, padx=8, pady=4)
            row.pack(fill=tk.X, pady=(0, 1))

            text_box = tk.Frame(row, bg=row_bg, cursor="hand2")
            text_box.pack(side=tk.LEFT, fill=tk.X, expand=True)

            name_lbl = tk.Label(
                text_box,
                text=Path(path_str).name,
                font=("Microsoft YaHei UI", 8, "bold"),
                fg=p["accent"] if is_cur else p["text"],
                bg=row_bg,
                anchor="w",
                cursor="hand2",
            )
            name_lbl.pack(fill=tk.X)
            path_lbl = tk.Label(
                text_box,
                text=path_str,
                font=("Consolas", 7),
                fg=p["muted"],
                bg=row_bg,
                anchor="w",
                cursor="hand2",
            )
            path_lbl.pack(fill=tk.X)

            del_btn = tk.Label(
                row,
                text="✕",
                bg=row_bg,
                fg=p["muted"],
                padx=7,
                pady=2,
                cursor="hand2",
                font=("Microsoft YaHei UI", 8, "bold"),
            )
            del_btn.pack(side=tk.RIGHT, padx=(6, 0))
            del_btn.bind("<ButtonRelease-1>", lambda _e, ps=path_str: self._remove_history_path(ps))
            del_btn.bind(
                "<Enter>",
                lambda _e, b=del_btn: b.configure(bg=p["danger_bg"], fg=p["danger"]),
            )
            del_btn.bind(
                "<Leave>",
                lambda _e, b=del_btn, bg=row_bg: b.configure(bg=bg, fg=p["muted"]),
            )

            def _select(_e: tk.Event, ps: str = path_str) -> None:
                self._set_config_path(ps, f"已选中：{Path(ps).name}", ok=None)

            for w_item in (text_box, name_lbl, path_lbl):
                w_item.bind("<ButtonRelease-1>", _select)

    def _auto_detect_config(self) -> None:
        url = self.url_var.get().strip() or DEFAULT_API_URL
        if not url.startswith(("http://", "https://")):
            url = "http://" + url
        secret = self.secret_var.get().strip()
        extra = [self.config_var.get().strip()] + self.config_history + self.hidden_config_paths
        found, msg = auto_detect_matching_config(api_url=url, secret=secret, extra_paths=extra)
        if found is not None:
            self._set_config_path(str(found), f"✅ {msg}", ok=True)
        else:
            self.detect_status_lbl.configure(fg=self.pal["warning"])
            self.detect_status_var.set(f"⚠️ {msg}")

    def _browse_config(self) -> None:
        initial_dir = str(BASE_DIR)
        cur = self.config_var.get().strip()
        if cur:
            p = Path(cur)
            if p.parent.is_dir():
                initial_dir = str(p.parent)
        file_path = filedialog.askopenfilename(
            parent=self,
            title="选择 FlClash 主配置文件 (.yaml)",
            initialdir=initial_dir,
            filetypes=[("YAML 配置文件", "*.yaml;*.yml"), ("所有文件", "*.*")],
        )
        if file_path:
            self._set_config_path(file_path, f"已选择：{Path(file_path).name}", ok=None)

    def _close(self) -> None:
        self.on_resize_saved(f"{self.winfo_width()}x{self.winfo_height()}")
        self.destroy()

    def _save(self) -> None:
        url = self.url_var.get().strip() or DEFAULT_API_URL
        if not url.startswith(("http://", "https://")):
            url = "http://" + url
        cfg_val = self.config_var.get().strip()
        if cfg_val:
            self._remember_path(cfg_val)
        self._emit_history_changed()
        self.on_save(url, self.secret_var.get().strip(), cfg_val)
        self._close()


# --- 主界面 ---


class SwitchConfigConfirmDialog(tk.Toplevel):
    """切换主配置后，当当前白名单与新配置规则段不一致时，提供明确动作按钮的三选一确认窗。"""

    def __init__(
        self,
        parent: tk.Tk,
        theme_name: str,
        cfg_name: str,
        cur_count: int,
        new_count: int,
        to_add: list[str],
        to_remove: list[str],
    ) -> None:
        super().__init__(parent)
        self.pal = THEMES[theme_name]
        self.result = "keep_only"  # 最安全默认动作：只切换，不改动

        self.withdraw()
        self.title("切换主配置：白名单差异确认")
        self.resizable(False, False)
        self.configure(bg=self.pal["bg"])
        self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", lambda: self._choose("keep_only"))

        card = tk.Frame(self, bg=self.pal["surface"], padx=18, pady=16)
        card.pack(fill=tk.BOTH, expand=True, padx=14, pady=14)

        tk.Label(
            card,
            text=f"已切换主配置为：{cfg_name}",
            font=("Microsoft YaHei UI", 11, "bold"),
            fg=self.pal["text"],
            bg=self.pal["surface"],
        ).pack(anchor="w")

        add_preview = "、".join(to_add[:6]) + (" 等" if len(to_add) > 6 else "")
        rm_preview = "、".join(to_remove[:6]) + (" 等" if len(to_remove) > 6 else "")
        lines = [
            f"当前白名单有 {cur_count} 项，新配置规则段已有 {new_count} 项。",
            f"若用当前白名单覆盖新配置：将新增 {len(to_add)} 项、移除 {len(to_remove)} 项。",
        ]
        if to_add:
            lines.append(f"• 将新增：{add_preview}")
        if to_remove:
            lines.append(f"• 将移除：{rm_preview}")
        lines.append("\n请选择处理方式（默认选中最安全的「只切换，不改动」）：")

        tk.Label(
            card,
            text="\n".join(lines),
            wraplength=460,
            justify="left",
            font=("Microsoft YaHei UI", 9),
            fg=self.pal["text_secondary"],
            bg=self.pal["surface"],
        ).pack(anchor="w", pady=(8, 16))

        btn_row = tk.Frame(card, bg=self.pal["surface"])
        btn_row.pack(fill=tk.X)

        self.overwrite_btn = tk.Button(
            btn_row,
            text="用当前白名单覆盖",
            command=lambda: self._choose("overwrite"),
            bg=self.pal["pill_bg"],
            fg=self.pal["text"],
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2",
            font=("Microsoft YaHei UI", 9),
        )
        self.overwrite_btn.pack(side=tk.LEFT)

        self.load_new_btn = tk.Button(
            btn_row,
            text="载入新配置的白名单",
            command=lambda: self._choose("load_new"),
            bg=self.pal["pill_bg"],
            fg=self.pal["text"],
            relief=tk.FLAT,
            padx=12,
            pady=6,
            cursor="hand2",
            font=("Microsoft YaHei UI", 9),
        )
        self.load_new_btn.pack(side=tk.LEFT, padx=(8, 0))

        self.keep_btn = tk.Button(
            btn_row,
            text="只切换，不改动",
            command=lambda: self._choose("keep_only"),
            bg=self.pal["accent"],
            fg=self.pal["accent_text"],
            relief=tk.FLAT,
            padx=14,
            pady=6,
            cursor="hand2",
            default=tk.ACTIVE,
            font=("Microsoft YaHei UI", 9, "bold"),
        )
        self.keep_btn.pack(side=tk.RIGHT, padx=(12, 0))

        self.bind("<Return>", lambda _e: self._choose("keep_only"))
        self.bind("<Escape>", lambda _e: self._choose("keep_only"))

        self.update_idletasks()
        self.deiconify()
        apply_dwm_dark_titlebar(self, theme_name == "dark")
        self.grab_set()
        self.keep_btn.focus_set()

    def _choose(self, action: str) -> None:
        self.result = action
        self.destroy()


def layout_resizable_row(row: tk.Frame, left: tk.Frame, right: tk.Frame) -> None:
    """空间不足时将右侧控件移到下一行。"""
    row.columnconfigure(1, weight=1)
    stacked = None

    def reflow(_event: tk.Event | None = None) -> None:
        nonlocal stacked
        try:
            if not (row.winfo_exists() and left.winfo_exists() and right.winfo_exists()):
                return
            inset = 2 * sum(
                row.winfo_pixels(str(row.cget(option)))
                for option in ("padx", "highlightthickness")
            )
            available = row.winfo_width() - inset
            needs_stack = available < left.winfo_reqwidth() + right.winfo_reqwidth() + 8
        except tk.TclError:
            return
        if needs_stack == stacked:
            return
        stacked = needs_stack
        left.grid(row=0, column=0, columnspan=2 if stacked else 1, sticky="w")
        right.grid(
            row=1 if stacked else 0,
            column=0 if stacked else 1,
            columnspan=2 if stacked else 1,
            sticky="w" if stacked else "e",
            padx=(0, 0) if stacked else (8, 0),
            pady=(6, 0) if stacked else (0, 0),
        )

    row.bind("<Configure>", reflow)
    left.bind("<Configure>", reflow)
    right.bind("<Configure>", reflow)
    reflow()


class AppProxyManagerUI:
    def __init__(self, root: tk.Tk, dpi_scale: float = 1.0) -> None:
        self.root = root
        self.dpi_scale = dpi_scale
        self.settings = load_ui_settings()
        self.theme_name = self.settings.get("theme", "dark")
        if self.theme_name not in THEMES:
            self.theme_name = "dark"
        self.pal = THEMES[self.theme_name]

        self.root.title(f"FlClash 分应用代理管理器 {APP_VERSION}")
        default_geom = f"{int(1120 * min(dpi_scale, 1.35))}x{int(700 * min(dpi_scale, 1.35))}"
        self.root.geometry(self.settings.get("geometry", default_geom))
        self.root.resizable(True, True)
        self.root.minsize(820, 550)

        ico_path = resolve_app_ico_path()
        if ico_path is not None:
            try:
                self.root.iconbitmap(default=str(ico_path))
            except Exception:
                pass
        self._app_icon_tk = ImageTk.PhotoImage(create_app_badge_icon(48))
        self.root.iconphoto(True, self._app_icon_tk)

        self._closed = False
        self._ui_queue: queue.SimpleQueue = queue.SimpleQueue()
        self.apps: dict[str, AppEntry] = {}
        self.selected_keys: dict[str, str] = {}
        self.saved_keys: dict[str, str] = {}
        self.row_to_key: dict[str, str] = {}
        self.key_to_row: dict[str, str] = {}
        self._hovered_row: str | None = None
        self.sort_col = "default"
        self.sort_reverse = False
        self.env_status = FlClashEnvStatus()

        main_cfg = self.settings.get("main_config_path", "")
        for exe in load_selected_rules(RULES_FILE, custom_config_path=main_cfg):
            self.selected_keys[exe.lower()] = exe
        self.saved_keys = dict(self.selected_keys)
        try:
            self.proxy_all = configured_proxy_all(resolve_per_app_config_file(main_cfg))
        except (OSError, UnicodeError):
            self.proxy_all = False

        self.icon_cache = IconCache(icon_size=max(20, int(20 * min(dpi_scale, 1.4))))
        self.auto_apply_var = tk.BooleanVar(value=bool(self.settings.get("auto_apply", False)))
        self.hide_on_min_var = tk.BooleanVar(
            value=bool(self.settings.get("hide_on_minimize", False))
        )
        self._tray_tip_shown = False
        self._close_tip_shown = False
        self.filter_var = tk.StringVar(value="all")
        self.search_var = tk.StringVar()
        self.manual_exe_var = tk.StringVar()
        self.status_var = tk.StringVar(value="正在初始化并扫描本机应用...")

        self._build_ui()
        self._apply_theme()
        self._bind_shortcuts()

        self.tray_icon = Win32TrayIcon(
            tooltip="FlClash 分应用代理管理器",
            on_restore=lambda: self._ui_queue.put(self.restore_from_tray),
            on_apply=lambda: self._ui_queue.put(self.tray_hot_reload),
            on_exit=lambda: self._ui_queue.put(self.quit_app),
        )
        self.tray_icon.start()

        self.root.bind("<Unmap>", self._on_root_unmap)
        self.root.protocol("WM_DELETE_WINDOW", self.on_window_close_button)
        self.root.after(40, self._drain_ui_queue)
        self.start_scan()
        self._schedule_env_poll(delay_ms=250)

    def _drain_ui_queue(self) -> None:
        if self._closed:
            return
        while True:
            try:
                fn = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except Exception:
                pass
        if not self._closed:
            self.root.after(40, self._drain_ui_queue)

    def _bind_shortcuts(self) -> None:
        self.root.bind("<Control-f>", lambda _e: self._focus_search())
        self.root.bind("<Control-s>", lambda _e: self.save_and_apply())
        self.root.bind("<F5>", lambda _e: self.start_scan())
        self.root.bind("<Escape>", lambda _e: self._clear_search())

    def _focus_search(self) -> None:
        self.search_entry.focus_set()
        self.search_entry.select_range(0, tk.END)

    def _clear_search(self) -> None:
        if self.search_var.get():
            self.search_var.set("")

    def _build_ui(self) -> None:
        self.style = ttk.Style(self.root)
        self.style.theme_use("clam")
        # 去掉树形展开箭头占位，让复选框与图标紧贴左侧对齐
        self.style.layout(
            "App.Treeview.Item",
            [
                (
                    "Treeitem.padding",
                    {
                        "sticky": "nswe",
                        "children": [
                            ("Treeitem.image", {"side": "left", "sticky": ""}),
                            ("Treeitem.text", {"sticky": "nswe"}),
                        ],
                    },
                )
            ],
        )

        self.tree_tooltip = TreeTooltip(self.root)
        btn_h = max(34, int(34 * min(self.dpi_scale, 1.35)))
        sm_btn_h = max(30, int(30 * min(self.dpi_scale, 1.35)))

        # 1. 顶部标题与主操作区 (8px 栅格)
        self.header_frame = tk.Frame(self.root, padx=16, pady=12)
        self.header_frame.pack(fill=tk.X)

        brand_left = tk.Frame(self.header_frame)
        self.brand_left = brand_left

        self.logo_tk = ImageTk.PhotoImage(create_app_badge_icon(40))
        self.logo_label = tk.Label(brand_left, image=self.logo_tk)
        self.logo_label.pack(side=tk.LEFT, padx=(0, 12))

        title_box = tk.Frame(brand_left)
        title_box.pack(side=tk.LEFT)
        self.title_box = title_box

        self.title_lbl = tk.Label(
            title_box,
            text="FlClash 分应用代理管理器",
            font=("Microsoft YaHei UI", 14, "bold"),
        )
        self.title_lbl.pack(anchor="w")
        self.subtitle_lbl = tk.Label(
            title_box,
            text="",
            font=("Microsoft YaHei UI", 8),
        )
        self.subtitle_lbl.pack(anchor="w", pady=(1, 0))

        header_actions = tk.Frame(self.header_frame)
        self.header_actions = header_actions

        self.proxy_mode_btn = RoundedButton(
            header_actions,
            text="切到全部应用代理",
            command=self.toggle_proxy_mode,
            variant="secondary",
            font=("Microsoft YaHei UI", 9),
            height=btn_h,
            padx=12,
        )
        self.proxy_mode_btn.pack(side=tk.LEFT, padx=(0, 8))
        self._update_proxy_mode_controls()

        self.tray_btn = RoundedButton(
            header_actions,
            text="— 隐藏到托盘",
            command=self.hide_to_tray,
            variant="ghost",
            font=("Microsoft YaHei UI", 9),
            height=btn_h,
            padx=10,
        )
        self.tray_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.theme_btn = RoundedButton(
            header_actions,
            text="☀ 浅色",
            command=self.toggle_theme,
            variant="ghost",
            font=("Microsoft YaHei UI", 9),
            height=btn_h,
            padx=10,
        )
        self.theme_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.api_btn = RoundedButton(
            header_actions,
            text="⚙ API 设置",
            command=self.open_api_settings,
            variant="ghost",
            font=("Microsoft YaHei UI", 9),
            height=btn_h,
            padx=10,
        )
        self.api_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.rescan_btn = RoundedButton(
            header_actions,
            text="↻ 重新扫描",
            command=self.start_scan,
            variant="secondary",
            font=("Microsoft YaHei UI", 9),
            height=btn_h,
            padx=12,
        )
        self.rescan_btn.pack(side=tk.LEFT, padx=(0, 8))

        self.save_btn = RoundedButton(
            header_actions,
            text="保存并热更新 (Ctrl+S)",
            command=self.save_and_apply,
            variant="primary",
            font=("Microsoft YaHei UI", 9, "bold"),
            height=btn_h,
            padx=16,
        )
        self.save_btn.pack(side=tk.LEFT)
        layout_resizable_row(self.header_frame, brand_left, header_actions)

        # 2. 环境自检状态条
        self.health_bar = tk.Frame(self.root, padx=16, pady=8)
        self.health_bar.pack(fill=tk.X)
        self.health_pills = tk.Frame(self.health_bar)
        self.health_options = tk.Frame(self.health_bar)

        self.pill_profile = self._create_health_pill(
            self.health_pills, "配置接入: 检测中...", self.show_health_guide
        )
        self.pill_tun = self._create_health_pill(
            self.health_pills, "TUN 网卡: 检测中...", self.show_health_guide
        )
        self.pill_sysproxy = self._create_health_pill(
            self.health_pills, "系统代理: 检测中...", self.show_health_guide
        )
        self.pill_api = self._create_health_pill(
            self.health_pills, "热更新 API: 检测中...", self.open_api_settings
        )

        self.auto_apply_chk = tk.Checkbutton(
            self.health_options,
            text="勾选即热更新",
            variable=self.auto_apply_var,
            command=self._on_auto_apply_toggle,
            font=("Microsoft YaHei UI", 8),
            relief=tk.FLAT,
            cursor="hand2",
        )
        self.auto_apply_chk.pack(side=tk.RIGHT)

        self.hide_min_chk = tk.Checkbutton(
            self.health_options,
            text="最小化隐藏任务栏图标",
            variable=self.hide_on_min_var,
            command=self._on_hide_min_toggle,
            font=("Microsoft YaHei UI", 8),
            relief=tk.FLAT,
            cursor="hand2",
        )
        self.hide_min_chk.pack(side=tk.RIGHT, padx=(0, 12))
        layout_resizable_row(self.health_bar, self.health_pills, self.health_options)

        # 3. 底部状态栏（先贴底 pack，确保任意窗口高度或 150% DPI 下永不被挤出屏幕）
        self.bottom_bar = tk.Frame(self.root, padx=16, pady=8)
        self.bottom_bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.status_lbl = tk.Label(
            self.bottom_bar,
            textvariable=self.status_var,
            font=("Microsoft YaHei UI", 8),
            anchor="w",
        )
        self.status_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.rules_link_lbl = tk.Label(
            self.bottom_bar,
            text="打开规则目录 ↗",
            font=("Microsoft YaHei UI", 8, "bold"),
            cursor="hand2",
            padx=6,
            pady=2,
        )
        self.rules_link_lbl.pack(side=tk.RIGHT, padx=(12, 0))
        self.rules_link_lbl.bind("<Button-1>", lambda _e: os.startfile(BASE_DIR))
        self.rules_link_lbl.bind(
            "<Enter>",
            lambda _e: self.rules_link_lbl.configure(
                font=("Microsoft YaHei UI", 8, "bold underline"),
                fg=self.pal["accent_hover"],
            ),
        )
        self.rules_link_lbl.bind(
            "<Leave>",
            lambda _e: self.rules_link_lbl.configure(
                font=("Microsoft YaHei UI", 8, "bold"),
                fg=self.pal["accent"],
            ),
        )

        self.shortcut_lbl = tk.Label(
            self.bottom_bar,
            text="Ctrl+F 搜索 · Space 勾选 · 右键 子进程 · Ctrl+S 保存",
            font=("Microsoft YaHei UI", 8),
        )
        self.shortcut_lbl.pack(side=tk.RIGHT)

        # 4. 主体双栏容器 (8px 栅格，左栏 70% / 右栏 30%)
        self.main_wrap = tk.Frame(self.root, padx=16, pady=12)
        self.main_wrap.pack(fill=tk.BOTH, expand=True)
        self.main_wrap.columnconfigure(0, weight=7, minsize=540)
        self.main_wrap.columnconfigure(1, weight=3, minsize=312)
        self.main_wrap.rowconfigure(0, weight=1)

        # --- 左栏: 应用库 ---
        self.left_card = tk.Frame(self.main_wrap, padx=16, pady=12)
        self.left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        # 分段筛选控件 + 批量操作
        filter_row = tk.Frame(self.left_card)
        filter_row.pack(fill=tk.X, pady=(0, 10))
        self.filter_row = filter_row
        self.filter_tabs = tk.Frame(filter_row)
        self.filter_actions = tk.Frame(filter_row)

        self.filter_seg = SegmentedTabs(
            self.filter_tabs,
            items=[
                ("all", "全部"),
                ("selected", "已勾选"),
                ("running", "正在运行"),
                ("net", "正在联网"),
            ],
            on_select=self.set_filter,
            height=btn_h,
        )
        self.filter_seg.pack(side=tk.LEFT)

        self.batch_clear_btn = RoundedButton(
            self.filter_actions,
            text="取消当前筛选",
            command=lambda: self.batch_select_visible(False),
            variant="subtle",
            font=("Microsoft YaHei UI", 8),
            height=sm_btn_h,
            padx=10,
        )
        self.batch_clear_btn.pack(side=tk.RIGHT)

        self.batch_select_btn = RoundedButton(
            self.filter_actions,
            text="全选当前筛选",
            command=lambda: self.batch_select_visible(True),
            variant="subtle",
            font=("Microsoft YaHei UI", 8),
            height=sm_btn_h,
            padx=10,
        )
        self.batch_select_btn.pack(side=tk.RIGHT, padx=(0, 8))
        layout_resizable_row(filter_row, self.filter_tabs, self.filter_actions)

        # 搜索条（带聚焦高亮边框）
        self.search_box = tk.Frame(self.left_card, padx=10, pady=6)
        self.search_box.pack(fill=tk.X, pady=(0, 10))
        self.search_icon_lbl = tk.Label(
            self.search_box, text="⌕", font=("Segoe UI Symbol", 11)
        )
        self.search_icon_lbl.pack(side=tk.LEFT, padx=(0, 6))

        self.search_var.trace_add("write", lambda *_: self._on_search_changed())
        self.search_entry = tk.Entry(
            self.search_box,
            textvariable=self.search_var,
            relief=tk.FLAT,
            font=("Microsoft YaHei UI", 9),
        )
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        bind_text_context_menu(self.search_entry, lambda: self.pal)

        self.search_placeholder = tk.Label(
            self.search_entry,
            text="搜索应用名称或进程名 (例如 chrome、steam) · Ctrl+F",
            font=("Microsoft YaHei UI", 9),
            cursor="xterm",
        )
        self.search_placeholder.place(relx=0.0, rely=0.5, anchor="w")
        self.search_placeholder.bind("<Button-1>", lambda _e: self.search_entry.focus_set())
        self.search_entry.bind("<FocusIn>", lambda _e: self._on_input_focus(self.search_box, True))
        self.search_entry.bind("<FocusOut>", lambda _e: self._on_input_focus(self.search_box, False))

        self.search_clear_btn = tk.Button(
            self.search_box,
            text="✕",
            command=self._clear_search,
            relief=tk.FLAT,
            padx=6,
            cursor="hand2",
            font=("Microsoft YaHei UI", 8),
        )
        self.search_clear_btn.pack(side=tk.RIGHT)

        # 应用表格（自适应列宽 + 细窄自定义滚动条）
        self.tree_wrap = tk.Frame(self.left_card)
        self.tree_wrap.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(
            self.tree_wrap,
            columns=("exe", "status"),
            show="tree headings",
            selectmode="browse",
            style="App.Treeview",
        )
        self.tree.heading("#0", text="应用名称（点击勾选）", command=lambda: self.sort_by("name"))
        self.tree.heading("exe", text="进程名 (.exe)", command=lambda: self.sort_by("exe"))
        self.tree.heading("status", text="状态 / 来源", command=lambda: self.sort_by("status"))

        self.tree.column("#0", width=260, minwidth=150, anchor=tk.W, stretch=True)
        self.tree.column("exe", width=170, minwidth=110, anchor=tk.W, stretch=True)
        self.tree.column("status", width=210, minwidth=120, anchor=tk.W, stretch=True)

        self.tree_sb = ThinScrollbar(
            self.tree_wrap, command=self.tree.yview, dpi_scale=self.dpi_scale
        )
        self.tree.configure(yscrollcommand=self.tree_sb.set)
        self.tree_wrap.rowconfigure(0, weight=1)
        self.tree_wrap.columnconfigure(0, weight=1)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree_sb.grid(row=0, column=1, sticky="ns", padx=(4, 0))
        self.tree.bind("<Configure>", self._on_tree_resize)

        self.tree.bind("<Button-1>", self.on_tree_click)
        self.tree.bind("<Button-3>", self.on_tree_right_click)
        self.tree.bind("<space>", self.on_tree_space)
        self.tree.bind("<Motion>", self.on_tree_motion)
        self.tree.bind("<Leave>", lambda _e: self._clear_hover())
        self.tree.bind("<MouseWheel>", lambda _e: self.tree_tooltip.hide(), add="+")

        self.context_menu = tk.Menu(self.root, tearoff=0, font=("Microsoft YaHei UI", 9))

        # --- 右栏: 已选白名单 + 快速添加 ---
        self.right_col = tk.Frame(self.main_wrap)
        self.right_col.grid(row=0, column=1, sticky="nsew")
        self.right_col.rowconfigure(0, weight=1)
        self.right_col.columnconfigure(0, weight=1)

        # 白名单卡片
        self.whitelist_card = tk.Frame(self.right_col, padx=16, pady=12)
        self.whitelist_card.grid(row=0, column=0, sticky="nsew", pady=(0, 12))

        wl_header = tk.Frame(self.whitelist_card)
        wl_header.pack(fill=tk.X, pady=(0, 10))
        self.wl_header = wl_header

        self.wl_title_lbl = tk.Label(
            wl_header,
            text="已选代理白名单 (0)",
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        self.wl_title_lbl.pack(side=tk.LEFT)

        self.clear_all_btn = RoundedButton(
            wl_header,
            text="清空全部",
            command=self.clear_all,
            variant="danger",
            font=("Microsoft YaHei UI", 8),
            height=26,
            padx=10,
            radius=6,
        )
        self.clear_all_btn.pack(side=tk.RIGHT)

        self.wl_canvas_wrap = tk.Frame(self.whitelist_card)
        self.wl_canvas_wrap.pack(fill=tk.BOTH, expand=True)

        self.wl_canvas = tk.Canvas(
            self.wl_canvas_wrap, width=220, height=200, highlightthickness=0, bd=0, yscrollincrement=1
        )
        self.wl_sb = ThinScrollbar(
            self.wl_canvas_wrap, command=self.wl_canvas.yview, dpi_scale=self.dpi_scale
        )
        self.wl_inner = tk.Frame(self.wl_canvas)
        self.wl_window_id = self.wl_canvas.create_window(
            (0, 0), window=self.wl_inner, anchor="nw"
        )
        self.wl_inner.bind("<Configure>", self._on_wl_inner_configure)
        self.wl_canvas.bind("<Configure>", self._on_wl_canvas_configure)
        self.wl_canvas.configure(yscrollcommand=self.wl_sb.set)
        # 先 pack 滚动条再 pack 画布，确保窄屏与 100% 缩放下滚动条永不被挤出视口，并保留 6px 间距
        self.wl_sb.pack(side=tk.RIGHT, fill=tk.Y, padx=(6, 0))
        self.wl_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.root.bind("<MouseWheel>", self._on_root_mousewheel, add="+")

        # 快速添加卡片
        self.add_card = tk.Frame(self.right_col, padx=16, pady=12)
        self.add_card.grid(row=1, column=0, sticky="ew")

        self.add_title_lbl = tk.Label(
            self.add_card,
            text="手动添加进程 / 选择文件",
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        self.add_title_lbl.pack(anchor="w", pady=(0, 8))

        add_input_row = tk.Frame(self.add_card)
        add_input_row.pack(fill=tk.X, pady=(0, 8))
        self.add_input_row = add_input_row

        self.manual_box = tk.Frame(add_input_row, padx=8, pady=5)
        self.manual_box.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        self.manual_entry = tk.Entry(
            self.manual_box,
            textvariable=self.manual_exe_var,
            relief=tk.FLAT,
            font=("Consolas", 9),
        )
        self.manual_entry.pack(fill=tk.X, expand=True)
        self.manual_entry.bind("<Return>", lambda _e: self.add_manual_exe())
        bind_text_context_menu(self.manual_entry, lambda: self.pal)

        self.manual_placeholder = tk.Label(
            self.manual_entry,
            text="输入进程名如 chrome.exe",
            font=("Microsoft YaHei UI", 8),
            cursor="xterm",
        )
        self.manual_placeholder.place(relx=0.0, rely=0.5, x=2, anchor="w")
        self.manual_placeholder.bind("<Button-1>", lambda _e: self.manual_entry.focus_set())
        self.manual_exe_var.trace_add("write", lambda *_: self._on_manual_input_changed())
        self.manual_entry.bind("<FocusIn>", lambda _e: self._on_input_focus(self.manual_box, True))
        self.manual_entry.bind("<FocusOut>", lambda _e: self._on_input_focus(self.manual_box, False))

        self.add_btn = RoundedButton(
            add_input_row,
            text="添加",
            command=self.add_manual_exe,
            variant="primary",
            font=("Microsoft YaHei UI", 9, "bold"),
            height=sm_btn_h + 2,
            padx=14,
        )
        self.add_btn.pack(side=tk.RIGHT)

        # 校验提示行：无内容时不 pack，避免在输入框与下方按钮间留出多余空白
        self.manual_hint_lbl = tk.Label(
            self.add_card,
            text="",
            font=("Microsoft YaHei UI", 8),
            anchor="w",
        )
        self._manual_hint_visible = False

        tool_btn_row = tk.Frame(self.add_card)
        tool_btn_row.pack(fill=tk.X)
        self.tool_btn_row = tool_btn_row
        tool_btn_row.columnconfigure(0, weight=1)
        tool_btn_row.columnconfigure(1, weight=1)

        self.browse_btn = RoundedButton(
            tool_btn_row,
            text="📂 浏览 .exe 文件...",
            command=self.browse_exe,
            variant="secondary",
            font=("Microsoft YaHei UI", 8),
            height=sm_btn_h + 2,
            padx=10,
            expand_fill=True,
        )
        self.browse_btn.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.sibling_btn = RoundedButton(
            tool_btn_row,
            text="🧩 同目录子进程",
            command=self.open_selected_siblings,
            variant="secondary",
            font=("Microsoft YaHei UI", 8),
            height=sm_btn_h + 2,
            padx=10,
            expand_fill=True,
        )
        self.sibling_btn.grid(row=0, column=1, sticky="ew")

    def _create_health_pill(self, parent: tk.Widget, text: str, cmd: callable) -> StatusPill:
        pill = StatusPill(parent, text=text, command=cmd, height=max(24, int(24 * min(self.dpi_scale, 1.3))))
        pill.pack(side=tk.LEFT, padx=(0, 8))
        return pill

    def _on_input_focus(self, box: tk.Frame, focused: bool) -> None:
        box.configure(
            highlightbackground=self.pal["border_focus"] if focused else self.pal["border"]
        )
        self._sync_placeholders()

    def _on_tree_resize(self, event: tk.Event) -> None:
        w = max(380, event.width - 4)
        col0 = max(160, int(w * 0.42))
        col1 = max(115, int(w * 0.26))
        col2 = max(125, w - col0 - col1)
        try:
            self.tree.column("#0", width=col0)
            self.tree.column("exe", width=col1)
            self.tree.column("status", width=col2)
        except Exception:
            pass

    def _on_manual_input_changed(self) -> None:
        self._sync_placeholders()
        self._update_manual_validation_hint()

    def _set_manual_hint(self, text: str, color: str) -> None:
        self.manual_hint_lbl.configure(text=text, fg=color)
        if text:
            if not self._manual_hint_visible:
                self.add_input_row.pack_configure(pady=(0, 4))
                self.manual_hint_lbl.pack(fill=tk.X, pady=(0, 6), before=self.tool_btn_row)
                self._manual_hint_visible = True
        else:
            if self._manual_hint_visible:
                self.manual_hint_lbl.pack_forget()
                self.add_input_row.pack_configure(pady=(0, 8))
                self._manual_hint_visible = False

    def _update_manual_validation_hint(self) -> None:
        """实时输入校验提示：代理客户端自身进程判断与 add_manual_exe() 保持完全一致。"""
        p = self.pal
        raw = self.manual_exe_var.get().strip()
        if not raw:
            self._set_manual_hint("", p["muted"])
            self.add_btn.configure(state=tk.NORMAL)
            return
        exe = os.path.basename(raw.strip('"'))
        needs_ext = not exe.lower().endswith(".exe")
        normalized = exe + ".exe" if needs_ext else exe
        key = normalized.lower()
        if key in PROXY_SELF_EXES:
            self._set_manual_hint(
                f"⚠ {normalized} 为代理客户端自身进程，不可加入白名单（防回环）",
                p["danger"],
            )
            self.add_btn.configure(state=tk.DISABLED)
        elif needs_ext:
            self._set_manual_hint(
                f"提示：添加时将自动补全为 {normalized}",
                p["muted"],
            )
            self.add_btn.configure(state=tk.NORMAL)
        else:
            self._set_manual_hint("", p["muted"])
            self.add_btn.configure(state=tk.NORMAL)

    def _apply_theme(self) -> None:
        self.pal = THEMES[self.theme_name]
        p = self.pal
        apply_dwm_dark_titlebar(self.root, self.theme_name == "dark")

        self.root.configure(bg=p["bg"])
        self.header_frame.configure(bg=p["surface"])
        self.brand_left.configure(bg=p["surface"])
        self.logo_label.configure(bg=p["surface"])
        self.title_box.configure(bg=p["surface"])
        self.title_lbl.configure(bg=p["surface"], fg=p["text"])
        self.subtitle_lbl.configure(bg=p["surface"], fg=p["muted"])
        self.header_actions.configure(bg=p["surface"])

        self.theme_btn.configure(
            text="☀ 浅色" if self.theme_name == "dark" else "🌙 深色"
        )
        for btn in (
            self.proxy_mode_btn,
            self.tray_btn,
            self.theme_btn,
            self.api_btn,
            self.rescan_btn,
            self.save_btn,
        ):
            btn.apply_palette(p, parent_bg=p["surface"])

        self.health_bar.configure(
            bg=p["surface_alt"],
            highlightthickness=1,
            highlightbackground=p["border"],
        )
        for frame in (self.health_pills, self.health_options):
            frame.configure(bg=p["surface_alt"])
        for chk in (self.auto_apply_chk, self.hide_min_chk):
            chk.configure(
                bg=p["surface_alt"],
                fg=p["text_secondary"],
                activebackground=p["surface_alt"],
                activeforeground=p["text"],
                selectcolor=p["input_bg"],
            )

        self.main_wrap.configure(bg=p["bg"])
        for card in (self.left_card, self.whitelist_card, self.add_card):
            card.configure(
                bg=p["surface"],
                highlightthickness=1,
                highlightbackground=p["border"],
            )

        for frame in (self.filter_row, self.filter_tabs, self.filter_actions):
            frame.configure(bg=p["surface"])
        self.batch_clear_btn.apply_palette(p, parent_bg=p["surface"])
        self.batch_select_btn.apply_palette(p, parent_bg=p["surface"])

        self.search_box.configure(
            bg=p["input_bg"],
            highlightthickness=1,
            highlightbackground=p["border"],
        )
        self.search_icon_lbl.configure(bg=p["input_bg"], fg=p["muted"])
        self.search_entry.configure(
            bg=p["input_bg"],
            fg=p["text"],
            insertbackground=p["text"],
        )
        self.search_placeholder.configure(bg=p["input_bg"], fg=p["muted"])
        self.manual_placeholder.configure(bg=p["input_bg"], fg=p["muted"])
        self.search_clear_btn.configure(
            bg=p["input_bg"],
            fg=p["muted"],
            activebackground=p["surface_hover"],
            activeforeground=p["text"],
        )

        self.tree_wrap.configure(
            bg=p["surface"], highlightthickness=1, highlightbackground=p["border"]
        )
        self.style.configure(
            "App.Treeview",
            background=p["surface"],
            fieldbackground=p["surface"],
            foreground=p["text"],
            rowheight=max(38, int(38 * min(self.dpi_scale, 1.35))),
            borderwidth=0,
            bordercolor=p["surface"],
            lightcolor=p["surface"],
            darkcolor=p["surface"],
            relief="flat",
            font=("Microsoft YaHei UI", 9),
        )
        self.style.configure(
            "App.Treeview.Heading",
            background=p["surface_alt"],
            foreground=p["muted"],
            borderwidth=0,
            padding=(10, 8),
            font=("Microsoft YaHei UI", 8, "bold"),
        )
        self.style.map(
            "App.Treeview.Heading",
            background=[("active", p["surface_hover"])],
            foreground=[("active", p["text"])],
        )
        self.style.map(
            "App.Treeview",
            background=[("selected", p["checked_hover"])],
            foreground=[("selected", p["text"])],
        )
        self.tree.tag_configure("checked", background=p["checked_row"], foreground=p["text"])
        self.tree.tag_configure("unchecked", background=p["surface"], foreground=p["text"])
        self.tree.tag_configure("hover", background=p["surface_hover"], foreground=p["text"])
        self.tree.tag_configure(
            "checked_hover", background=p["checked_hover"], foreground=p["text"]
        )
        self.tree_sb.apply_palette(p, track_bg=p["surface"])

        self.right_col.configure(bg=p["bg"])
        self.wl_header.configure(bg=p["surface"])
        self.wl_title_lbl.configure(bg=p["surface"], fg=p["text"])
        self.clear_all_btn.apply_palette(p, parent_bg=p["surface"])
        self.wl_canvas_wrap.configure(bg=p["surface"])
        self.wl_canvas.configure(bg=p["surface"])
        self.wl_inner.configure(bg=p["surface"])
        self.wl_sb.apply_palette(p, track_bg=p["surface"])

        self.add_title_lbl.configure(bg=p["surface"], fg=p["text"])
        self.add_input_row.configure(bg=p["surface"])
        self.manual_box.configure(
            bg=p["input_bg"],
            highlightthickness=1,
            highlightbackground=p["border"],
        )
        self.manual_entry.configure(
            bg=p["input_bg"],
            fg=p["text"],
            insertbackground=p["text"],
        )
        self.manual_hint_lbl.configure(bg=p["surface"], fg=p["muted"])
        self.add_btn.apply_palette(p, parent_bg=p["surface"])
        self.tool_btn_row.configure(bg=p["surface"])
        self.browse_btn.apply_palette(p, parent_bg=p["surface"])
        self.sibling_btn.apply_palette(p, parent_bg=p["surface"])

        self.bottom_bar.configure(
            bg=p["surface_alt"],
            highlightthickness=1,
            highlightbackground=p["border"],
        )
        self.status_lbl.configure(bg=p["surface_alt"], fg=p["text_secondary"])
        self.rules_link_lbl.configure(bg=p["surface_alt"], fg=p["accent"])
        self.shortcut_lbl.configure(bg=p["surface_alt"], fg=p["muted"])

        self._update_filter_pills()
        self._render_health_pills()
        self._sync_placeholders()
        self._update_manual_validation_hint()
        self.refresh_table()
        self.refresh_whitelist_panel()

    def _on_search_changed(self) -> None:
        self._sync_placeholders()
        self.refresh_table()

    def _sync_placeholders(self) -> None:
        if self.search_var.get() or self.root.focus_get() == self.search_entry:
            self.search_placeholder.place_forget()
        else:
            self.search_placeholder.place(relx=0.0, rely=0.5, anchor="w")

        if self.manual_exe_var.get() or self.root.focus_get() == self.manual_entry:
            self.manual_placeholder.place_forget()
        else:
            self.manual_placeholder.place(relx=0.0, rely=0.5, x=4, anchor="w")

    def toggle_theme(self) -> None:
        self.theme_name = "light" if self.theme_name == "dark" else "dark"
        self.settings["theme"] = self.theme_name
        save_ui_settings(self.settings)
        self._apply_theme()

    def _on_auto_apply_toggle(self) -> None:
        self.settings["auto_apply"] = bool(self.auto_apply_var.get())
        save_ui_settings(self.settings)
        if self.auto_apply_var.get() and self._is_dirty():
            self.save_and_apply()

    def _update_proxy_mode_controls(self) -> None:
        current = "全部应用代理" if self.proxy_all else "白名单代理"
        next_mode = "白名单代理" if self.proxy_all else "全部应用代理"
        cfg_name = resolve_per_app_config_file(self.settings.get("main_config_path", "")).name
        self.subtitle_lbl.configure(text=f"{APP_VERSION} · 已保存模式 · {current} · {cfg_name}")
        self.proxy_mode_btn.configure(text=f"切到{next_mode}")

    def toggle_proxy_mode(self) -> None:
        self.save_and_apply(proxy_all=not self.proxy_all)

    def _is_dirty(self) -> bool:
        return set(self.selected_keys.keys()) != set(self.saved_keys.keys())

    def _update_save_button_state(self) -> None:
        if self._is_dirty():
            diff = len(set(self.selected_keys) ^ set(self.saved_keys))
            self.save_btn.configure(text=f"● 保存并热更新 ({diff}项改动)")
        else:
            self.save_btn.configure(text="保存并热更新 (Ctrl+S)")

    # --- 扫描与图标加载 ---

    def start_scan(self) -> None:
        self.status_var.set("🔄 正在扫描本机应用、桌面快捷方式与运行进程...")
        self.rescan_btn.configure(state=tk.DISABLED)
        threading.Thread(target=self._scan_worker, daemon=True).start()

    def _scan_worker(self) -> None:
        t0 = time.time()
        apps = collect_all_apps(list(self.selected_keys.values()))
        # 注入 Mihomo 检测到的实时联网进程
        for low, (exe, proc_path) in self.env_status.live_net_processes.items():
            if low in apps:
                apps[low].net_active = True
                apps[low].running = True
                if proc_path and not apps[low].exe_path:
                    apps[low].exe_path = proc_path
                apps[low].sources.add("FlClash捕获")
            elif low not in SYSTEM_NOISE_EXES:
                apps[low] = AppEntry(
                    exe=exe,
                    display_name=_friendly_process_name(exe, proc_path),
                    exe_path=proc_path,
                    running=True,
                    net_active=True,
                    sources={"FlClash捕获"},
                )
        elapsed = time.time() - t0
        if not self._closed:
            self._ui_queue.put(lambda: self._on_scan_done(apps, elapsed))

    def _on_scan_done(self, apps: dict[str, AppEntry], elapsed: float) -> None:
        if self._closed:
            return
        self.apps = apps
        self.rescan_btn.configure(state=tk.NORMAL)
        self._update_filter_pills()
        self.refresh_table()
        self.refresh_whitelist_panel()
        self.status_var.set(
            f"✅ 扫描完成（耗时 {elapsed:.2f}s），共发现 {len(apps)} 个应用 · 正在后台加载应用图标..."
        )
        threading.Thread(target=self._icon_loader_worker, daemon=True).start()

    def _icon_loader_worker(self) -> None:
        updated_keys: list[str] = []
        # 优先加载已勾选与运行中的应用图标
        ordered = sorted(
            self.apps.values(),
            key=lambda e: (0 if e.key in self.selected_keys else 1, 0 if e.running else 1),
        )
        for entry in ordered:
            if self._closed:
                return
            if self.icon_cache.load_icon_for_entry(entry):
                updated_keys.append(entry.key)
                if len(updated_keys) >= 20:
                    batch = updated_keys[:]
                    updated_keys.clear()
                    self._ui_queue.put(lambda b=batch: self._refresh_row_icons(b))
        if updated_keys and not self._closed:
            self._ui_queue.put(lambda b=updated_keys: self._refresh_row_icons(b))
        if not self._closed:
            self._ui_queue.put(
                lambda: self.status_var.set(
                    f"✅ 就绪 · 共 {len(self.apps)} 个应用（点击任意行即可勾选/取消，右键可查同目录子进程）"
                )
            )

    def _refresh_row_icons(self, keys: list[str]) -> None:
        if self._closed:
            return
        need_wl_refresh = False
        for key in keys:
            row_id = self.key_to_row.get(key)
            entry = self.apps.get(key)
            if row_id and entry and self.tree.exists(row_id):
                checked = key in self.selected_keys
                img = self.icon_cache.get_row_tk(self.theme_name, entry, checked)
                self.tree.item(row_id, image=img)
            if key in self.selected_keys:
                need_wl_refresh = True
        if need_wl_refresh:
            self.refresh_whitelist_panel()

    # --- FlClash 环境健康监控 ---

    def _schedule_env_poll(self, delay_ms: int = 5000) -> None:
        if not self._closed:
            self.root.after(delay_ms, self._start_env_poll)

    def _start_env_poll(self) -> None:
        if self._closed:
            return
        threading.Thread(target=self._env_poll_worker, daemon=True).start()

    def _env_poll_worker(self) -> None:
        running_keys = {k for k, e in self.apps.items() if e.running}
        status = inspect_flclash_environment(
            self.settings.get("api_url", DEFAULT_API_URL),
            self.settings.get("secret", ""),
            running_keys=running_keys if self.apps else None,
        )
        if not self._closed:
            self._ui_queue.put(lambda: self._on_env_poll_done(status))

    def _on_env_poll_done(self, status: FlClashEnvStatus) -> None:
        if self._closed:
            return
        self.env_status = status
        # 若从 Mihomo API 捕获到未在列表里的联网进程，自动补入
        added_new = False
        for low, (exe, proc_path) in status.live_net_processes.items():
            if low in self.apps:
                self.apps[low].net_active = True
                self.apps[low].running = True
                if proc_path and not self.apps[low].exe_path:
                    self.apps[low].exe_path = proc_path
                self.apps[low].sources.add("FlClash捕获")
            elif low not in SYSTEM_NOISE_EXES and low not in PROXY_SELF_EXES:
                self.apps[low] = AppEntry(
                    exe=exe,
                    display_name=_friendly_process_name(exe, proc_path),
                    exe_path=proc_path,
                    running=True,
                    net_active=True,
                    sources={"FlClash捕获"},
                )
                added_new = True
        if added_new:
            self._update_filter_pills()
            self.refresh_table()

        self._render_health_pills()
        self._schedule_env_poll(6000)

    def _render_health_pills(self) -> None:
        p = self.pal
        s = self.env_status
        bar_bg = p["surface_alt"]

        if s.api_online and (s.proxy_all_active or s.per_app_profile_active is True):
            if s.mode.lower() != "rule":
                self.pill_profile.set_status("FlClash 未使用规则模式", "warn", p, bar_bg)
            elif s.proxy_all_active != self.proxy_all:
                self.pill_profile.set_status("运行模式与保存模式不同", "warn", p, bar_bg)
            elif s.proxy_all_active:
                self.pill_profile.set_status("全部应用代理", "warn", p, bar_bg)
            else:
                self.pill_profile.set_status("白名单代理", "info", p, bar_bg)
        elif s.per_app_profile_active is False:
            self.pill_profile.set_status("未导入 per-app 配置", "warn", p, bar_bg)
        else:
            self.pill_profile.set_status("运行模式待确认", "neutral", p, bar_bg)

        if s.tun_enabled is True:
            self.pill_tun.set_status("TUN 虚拟网卡已开", "ok", p, bar_bg)
        elif s.tun_enabled is False:
            self.pill_tun.set_status("TUN 未开启", "warn", p, bar_bg)
        else:
            self.pill_tun.set_status("TUN 未知", "neutral", p, bar_bg)

        if s.system_proxy_enabled is False:
            self.pill_sysproxy.set_status("系统代理已关闭", "neutral", p, bar_bg)
        elif s.system_proxy_enabled is True:
            self.pill_sysproxy.set_status("建议关闭系统代理", "warn", p, bar_bg)
        else:
            self.pill_sysproxy.set_status("系统代理未知", "neutral", p, bar_bg)

        if s.api_online:
            ver = f" ({s.api_version})" if s.api_version else ""
            self.pill_api.set_status(f"热更新在线{ver}", "ok", p, bar_bg)
        elif s.api_error == "需要 Secret 鉴权":
            self.pill_api.set_status("API 需要密钥", "warn", p, bar_bg)
        else:
            self.pill_api.set_status("热更新 API 未开启", "neutral", p, bar_bg)

    def show_health_guide(self) -> None:
        s = self.env_status
        cfg_file = resolve_per_app_config_file(self.settings.get("main_config_path", ""))
        live_mode = (
            "全部应用代理" if s.proxy_all_active else
            "白名单代理" if s.per_app_profile_active else "待确认"
        )
        lines = [
            "白名单代理只代理勾选的应用。全部应用代理将普通外网流量交给同一个代理组。",
            "",
            f"1. 运行规则：{live_mode}。请在 FlClash 中使用「规则」模式。",
            f"   请在 FlClash「配置 → + → 从文件导入」只导入：\n   {cfg_file}",
            "   （注意：不要单独导入 proxy-apps.yaml，它只是规则数据文件！如果之前导入过请删除）",
            "",
            f"2. TUN 虚拟网卡：{'已开启' if s.tun_enabled else '未开启或未知'}",
            "   在 FlClash 仪表盘开启「虚拟网卡 (TUN)」开关（否则无法识别应用进程）。",
            "",
            f"3. 系统代理：{'当前开着（建议关闭！）' if s.system_proxy_enabled else '已关闭'}",
            "   如果开着「系统代理」，浏览器和许多软件会直接走 7890 端口而绕过进程分流。",
            "",
            f"4. 热更新接口：{'已连接' if s.api_online else '未开启 (' + s.api_error + ')'}",
            "   在 FlClash「设置 → 基本配置 → 外部控制」填入 127.0.0.1:9090，点击保存即可秒生效。",
            "",
            "提示：部分应用（如 Antigravity）会通过后台子进程（如 language_server.exe）联网，",
            "可切换到「正在联网」标签或右键应用 →「查看同目录其他 .exe」一并勾选。",
        ]
        messagebox.showinfo("FlClash 分应用代理环境检查", "\n".join(lines), parent=self.root)

    def open_api_settings(self) -> None:
        ApiSettingsDialog(
            self.root,
            self.theme_name,
            self.settings.get("api_url", DEFAULT_API_URL),
            self.settings.get("secret", ""),
            self.settings.get("main_config_path", ""),
            self.env_status.detected_controller,
            on_save=self._on_api_settings_saved,
            geometry=self.settings["api_geometry"],
            on_resize_saved=self._save_api_geometry,
            config_history=self.settings.get("config_history", []),
            hidden_config_paths=self.settings.get("hidden_config_paths", []),
            on_history_changed=self._save_config_history,
        )

    def _save_config_history(self, history: list[str], hidden: list[str]) -> None:
        self.settings["config_history"] = history
        self.settings["hidden_config_paths"] = hidden
        save_ui_settings(self.settings)

    def _save_api_geometry(self, geometry: str) -> None:
        self.settings["api_geometry"] = geometry
        save_ui_settings(self.settings)

    def _confirm_preflight_mismatch(
        self, cfg_path: Path, pf_status: str, pf_reasons: list[str]
    ) -> bool:
        reason_text = "\n".join(f"• {r}" for r in pf_reasons)
        return messagebox.askyesno(
            "热更新结构预检拦截",
            f"目标主配置（{cfg_path.name}）与 FlClash 当前运行配置不一致或无法确认：\n\n"
            f"{reason_text}\n\n"
            "本地配置文件已安全保存。直接热更新会覆盖 FlClash 内存中的代理组与节点。\n"
            "确定仍要继续热更新吗？（建议选「否」，在 FlClash 中确认当前启用的配置后再热更新）",
            default=messagebox.NO,
            parent=self.root,
        )

    def _on_api_settings_saved(self, url: str, secret: str, main_config_path: str) -> None:
        prev_cfg_file = resolve_per_app_config_file(self.settings.get("main_config_path", ""))
        self.settings["api_url"] = url
        self.settings["secret"] = secret
        self.settings["main_config_path"] = main_config_path
        save_ui_settings(self.settings)

        cfg_file = resolve_per_app_config_file(main_config_path)
        switched = prev_cfg_file.resolve() != cfg_file.resolve()
        try:
            self.proxy_all = configured_proxy_all(cfg_file)
        except (OSError, UnicodeError):
            pass
        self._update_proxy_mode_controls()
        self._start_env_poll()

        # 切换主配置后：比对当前白名单（proxy-apps.yaml / 界面勾选）与新配置已有规则段，不一致时弹窗让用户确认
        if switched and cfg_file.is_file():
            existing_exes = extract_marker_block_exes(cfg_file)
            if existing_exes is not None:
                cur_map = {k: v for k, v in self.selected_keys.items()}
                new_map = {e.lower(): e for e in existing_exes}
                to_add = sorted(cur_map[k] for k in (set(cur_map) - set(new_map)))
                to_remove = sorted(new_map[k] for k in (set(new_map) - set(cur_map)))
                if to_add or to_remove:
                    dlg = SwitchConfigConfirmDialog(
                        self.root,
                        self.theme_name,
                        cfg_file.name,
                        len(cur_map),
                        len(new_map),
                        to_add,
                        to_remove,
                    )
                    self.root.wait_window(dlg)
                    choice = dlg.result
                    if choice == "overwrite":
                        self.save_and_apply(silent=False)
                        return
                    if choice == "load_new":
                        self.selected_keys = dict(new_map)
                        self.saved_keys = dict(new_map)
                        for low, exe in new_map.items():
                            if low not in self.apps:
                                self.apps[low] = AppEntry(
                                    exe=exe,
                                    display_name=exe[:-4] if exe.lower().endswith(".exe") else exe,
                                    sources={"当前规则"},
                                )
                        try:
                            save_selected_rules(RULES_FILE, list(new_map.values()))
                        except Exception:
                            pass
                        self._update_filter_pills()
                        self.refresh_table()
                        self.refresh_whitelist_panel()
                        self._update_save_button_state()
                        self.status_var.set(
                            f"✅ 已载入 {cfg_file.name} 中的 {len(new_map)} 项规则到白名单"
                        )
                        return

        # 统一走唯一热更新入口（dry_run=True，只读测试预检，绝不无条件 PUT /configs 覆盖）
        ok, msg, _ = hot_reload_config(
            config_path=cfg_file,
            api_url=url,
            secret=secret,
            default_node=self.settings.get("default_proxy_node", ""),
            dry_run=True,
        )
        self.status_var.set(("✅ 已保存设置：" if ok else "⚠️ 已保存设置：") + msg)

    # --- 表格过滤、排序与勾选 ---

    def set_filter(self, mode: str) -> None:
        self.filter_var.set(mode)
        self._update_filter_pills()
        self.refresh_table()

    def _update_filter_pills(self) -> None:
        counts = {
            "all": len(self.apps),
            "selected": len(self.selected_keys),
            "running": sum(1 for e in self.apps.values() if e.running),
            "net": sum(1 for e in self.apps.values() if e.net_active),
        }
        self.filter_seg.update_state(self.filter_var.get(), counts, self.pal)

    def sort_by(self, col: str) -> None:
        if self.sort_col == col:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_col = col
            self.sort_reverse = False
        self.refresh_table()

    def _get_filtered_entries(self) -> list[AppEntry]:
        query = self.search_var.get().strip().lower()
        mode = self.filter_var.get()

        filtered = []
        for entry in self.apps.values():
            is_checked = entry.key in self.selected_keys
            if mode == "selected" and not is_checked:
                continue
            if mode == "running" and not entry.running:
                continue
            if mode == "net" and not entry.net_active:
                continue
            if (
                query
                and query not in entry.display_name.lower()
                and query not in entry.exe.lower()
            ):
                continue
            filtered.append(entry)

        if self.sort_col == "name":
            filtered.sort(key=lambda e: e.display_name.lower(), reverse=self.sort_reverse)
        elif self.sort_col == "exe":
            filtered.sort(key=lambda e: e.exe.lower(), reverse=self.sort_reverse)
        elif self.sort_col == "status":
            filtered.sort(
                key=lambda e: (0 if e.net_active else 1, 0 if e.running else 1, e.display_name.lower()),
                reverse=self.sort_reverse,
            )
        else:
            filtered.sort(
                key=lambda e: (
                    0 if e.key in self.selected_keys else 1,
                    0 if e.net_active else 1,
                    0 if e.running else 1,
                    e.display_name.lower(),
                )
            )
        return filtered

    def _format_status_compact(self, entry: AppEntry) -> str:
        tags: list[str] = []
        if entry.net_active:
            tags.append("● 联网中")
        elif entry.running:
            tags.append("● 运行中")
        short_map = {
            "FlClash捕获": "FlClash",
            "桌面快捷方式": "桌面",
            "开始菜单": "菜单",
            "同目录子进程": "子进程",
        }
        for src in sorted(s for s in entry.sources if s not in ("运行中", "联网中")):
            tags.append(short_map.get(src, src))
        return " · ".join(tags)

    def _format_entry_tooltip(self, entry: AppEntry) -> str:
        tags: list[str] = []
        if entry.net_active:
            tags.append("联网中")
        elif entry.running:
            tags.append("运行中")
        for src in sorted(s for s in entry.sources if s not in ("运行中", "联网中")):
            tags.append(src)
        lines = [
            f"{entry.display_name}  ({entry.exe})",
            f"状态 / 来源：{' / '.join(tags) if tags else '—'}",
        ]
        if entry.exe_path:
            lines.append(f"路径：{entry.exe_path}")
        return "\n".join(lines)

    def refresh_table(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self.row_to_key.clear()
        self.key_to_row.clear()
        self._hovered_row = None
        self.tree_tooltip.hide()

        for entry in self._get_filtered_entries():
            is_checked = entry.key in self.selected_keys
            row_img = self.icon_cache.get_row_tk(self.theme_name, entry, is_checked)
            row_id = self.tree.insert(
                "",
                tk.END,
                text="  " + entry.display_name,
                image=row_img,
                values=(entry.exe, self._format_status_compact(entry)),
                tags=("checked" if is_checked else "unchecked",),
            )
            self.row_to_key[row_id] = entry.key
            self.key_to_row[entry.key] = row_id

        self._update_save_button_state()

    def refresh_whitelist_panel(self) -> None:
        p = self.pal
        for w in self.wl_inner.winfo_children():
            w.destroy()

        count = len(self.selected_keys)
        self.wl_title_lbl.configure(text=f"已选代理白名单 ({count})")
        self.clear_all_btn.configure(state=tk.NORMAL if count > 0 else tk.DISABLED)

        if count == 0:
            empty = tk.Label(
                self.wl_inner,
                text="暂无应用走代理\n\n在左侧列表点击任意应用勾选，\n或从下方手动添加 / 浏览 .exe",
                justify="center",
                font=("Microsoft YaHei UI", 9),
                fg=p["muted"],
                bg=p["surface"],
                pady=36,
            )
            empty.pack(fill=tk.BOTH, expand=True)
            return

        selected_entries = sorted(
            (
                self.apps.get(k)
                or AppEntry(exe=exe, display_name=exe[:-4] if exe.lower().endswith(".exe") else exe)
                for k, exe in self.selected_keys.items()
            ),
            key=lambda e: e.display_name.lower(),
        )

        for entry in selected_entries:
            item = tk.Frame(
                self.wl_inner,
                bg=p["surface_alt"],
                padx=10,
                pady=8,
                highlightthickness=1,
                highlightbackground=p["border"],
            )
            item.pack(fill=tk.X, pady=(0, 8))

            icon_tk = self.icon_cache.get_small_tk(entry)
            icon_lbl = tk.Label(item, image=icon_tk, bg=p["surface_alt"])
            icon_lbl.image = icon_tk
            icon_lbl.pack(side=tk.LEFT, padx=(0, 10))

            info = tk.Frame(item, bg=p["surface_alt"])
            info.pack(side=tk.LEFT, fill=tk.X, expand=True)

            title_text = ("● " if entry.running else "") + entry.display_name
            title_lbl = tk.Label(
                info,
                text=title_text,
                font=("Microsoft YaHei UI", 9, "bold"),
                fg=p["success"] if entry.running else p["text"],
                bg=p["surface_alt"],
                anchor="w",
            )
            title_lbl.pack(fill=tk.X)

            exe_lbl = tk.Label(
                info,
                text=entry.exe,
                font=("Consolas", 8),
                fg=p["muted"],
                bg=p["surface_alt"],
                anchor="w",
            )
            exe_lbl.pack(fill=tk.X, pady=(1, 0))

            rm_btn = tk.Label(
                item,
                text="✕",
                bg=p["surface_alt"],
                fg=p["muted"],
                padx=7,
                pady=3,
                cursor="hand2",
                font=("Microsoft YaHei UI", 9, "bold"),
            )
            rm_btn.pack(side=tk.RIGHT, padx=(6, 0))
            rm_btn.bind("<ButtonRelease-1>", lambda _e, k=entry.key: self._remove_selected_key(k))
            rm_btn.bind(
                "<Enter>",
                lambda _e, b=rm_btn, pal=p: b.configure(bg=pal["danger_bg"], fg=pal["danger"]),
            )
            rm_btn.bind(
                "<Leave>",
                lambda _e, b=rm_btn, pal=p: b.configure(bg=pal["surface_alt"], fg=pal["muted"]),
            )

            # 卡片悬停时轻微提亮边框，增强层级感
            def _bind_card_hover(card_w: tk.Frame, widgets: tuple[tk.Widget, ...]) -> None:
                def _enter(_e: tk.Event) -> None:
                    card_w.configure(highlightbackground=p["accent"])

                def _leave(_e: tk.Event) -> None:
                    card_w.configure(highlightbackground=p["border"])

                for w_item in widgets:
                    w_item.bind("<Enter>", _enter, add="+")
                    w_item.bind("<Leave>", _leave, add="+")

            _bind_card_hover(item, (item, icon_lbl, info, title_lbl, exe_lbl))

    def _on_wl_canvas_configure(self, event: tk.Event) -> None:
        self.wl_canvas.itemconfigure(self.wl_window_id, width=event.width)
        self._on_wl_inner_configure()

    def _on_wl_inner_configure(self, _event: tk.Event | None = None) -> None:
        self.wl_inner.update_idletasks()
        w = max(1, self.wl_canvas.winfo_width())
        req_h = self.wl_inner.winfo_reqheight()
        bbox = self.wl_canvas.bbox("all")
        content_h = max(req_h, bbox[3] if bbox else 0)
        if content_h > 0:
            self.wl_canvas.configure(scrollregion=(0, 0, w, content_h))
            vis_h = max(1, self.wl_canvas.winfo_height())
            if content_h <= vis_h:
                self.wl_canvas.yview_moveto(0.0)
        else:
            self.wl_canvas.configure(scrollregion=(0, 0, w, 0))
            self.wl_canvas.yview_moveto(0.0)

    def _on_root_mousewheel(self, event: tk.Event) -> str | None:
        try:
            target = self.root.winfo_containing(event.x_root, event.y_root)
        except Exception:
            return None
        if _is_descendant(target, self.wl_canvas_wrap):
            return _smooth_scroll_canvas(self.wl_canvas, event.delta, px_per_notch=52)
        return None

    def _remove_selected_key(self, key: str) -> None:
        if key not in self.selected_keys:
            return
        del self.selected_keys[key]
        row_id = self.key_to_row.get(key)
        entry = self.apps.get(key)
        if row_id and entry and self.tree.exists(row_id):
            self.tree.item(
                row_id,
                image=self.icon_cache.get_row_tk(self.theme_name, entry, False),
                tags=("unchecked",),
            )
        elif self.filter_var.get() == "selected":
            self.refresh_table()
        self._after_selection_changed()

    def _toggle_key(self, key: str, row_id: str | None = None) -> None:
        entry = self.apps.get(key)
        if not entry:
            return
        if key in self.selected_keys:
            del self.selected_keys[key]
            checked = False
        else:
            self.selected_keys[key] = entry.exe
            checked = True

        if row_id and self.tree.exists(row_id):
            if self.filter_var.get() == "selected" and not checked:
                self.refresh_table()
            else:
                self.tree.item(
                    row_id,
                    image=self.icon_cache.get_row_tk(self.theme_name, entry, checked),
                    tags=("checked" if checked else "unchecked",),
                )
        self._after_selection_changed()

    def _after_selection_changed(self) -> None:
        self._update_filter_pills()
        self.refresh_whitelist_panel()
        self._update_save_button_state()
        if self.auto_apply_var.get():
            self.save_and_apply(silent=True)

    def on_tree_click(self, event: tk.Event) -> None:
        region = self.tree.identify("region", event.x, event.y)
        if region not in ("tree", "cell"):
            return
        row_id = self.tree.identify_row(event.y)
        if row_id and row_id in self.row_to_key:
            self.tree.selection_set(row_id)
            self._toggle_key(self.row_to_key[row_id], row_id)

    def on_tree_space(self, _event: tk.Event) -> None:
        for row_id in self.tree.selection():
            if row_id in self.row_to_key:
                self._toggle_key(self.row_to_key[row_id], row_id)

    def on_tree_motion(self, event: tk.Event) -> None:
        row_id = self.tree.identify_row(event.y)
        if row_id and self.tree.exists(row_id) and row_id in self.row_to_key:
            key = self.row_to_key[row_id]
            entry = self.apps.get(key)
            if entry:
                self.tree_tooltip.schedule(
                    row_id, event.x_root, event.y_root, self._format_entry_tooltip(entry), self.pal
                )
        else:
            self.tree_tooltip.hide()

        if row_id == self._hovered_row:
            return
        self._clear_hover(hide_tip=False)
        if row_id and self.tree.exists(row_id):
            self._hovered_row = row_id
            key = self.row_to_key.get(row_id, "")
            hover_tag = "checked_hover" if key in self.selected_keys else "hover"
            self.tree.item(row_id, tags=(hover_tag,))

    def _clear_hover(self, hide_tip: bool = True) -> None:
        if hide_tip:
            self.tree_tooltip.hide()
        if self._hovered_row and self.tree.exists(self._hovered_row):
            key = self.row_to_key.get(self._hovered_row, "")
            tag = "checked" if key in self.selected_keys else "unchecked"
            self.tree.item(self._hovered_row, tags=(tag,))
        self._hovered_row = None

    def on_tree_right_click(self, event: tk.Event) -> None:
        row_id = self.tree.identify_row(event.y)
        if not row_id or row_id not in self.row_to_key:
            return
        self.tree.selection_set(row_id)
        key = self.row_to_key[row_id]
        entry = self.apps.get(key)
        if not entry:
            return

        p = self.pal
        self.context_menu.delete(0, tk.END)
        self.context_menu.configure(
            bg=p["surface"],
            fg=p["text"],
            activebackground=p["accent"],
            activeforeground="#FFFFFF",
        )
        is_checked = key in self.selected_keys
        self.context_menu.add_command(
            label="✕ 取消代理" if is_checked else "✓ 勾选走代理",
            command=lambda: self._toggle_key(key, row_id),
        )
        self.context_menu.add_command(
            label=f"📋 复制进程名 ({entry.exe})",
            command=lambda: self._copy_text(entry.exe),
        )
        if entry.exe_path and os.path.isfile(entry.exe_path):
            self.context_menu.add_separator()
            self.context_menu.add_command(
                label="🧩 查看同目录其他 .exe...",
                command=lambda: self._open_siblings_for_entry(entry),
            )
            self.context_menu.add_command(
                label="📂 打开文件所在位置",
                command=lambda: subprocess.Popen(["explorer", "/select,", entry.exe_path]),
            )
        self.context_menu.tk_popup(event.x_root, event.y_root)

    def _copy_text(self, text: str) -> None:
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_var.set(f"📋 已复制进程名: {text}")

    def open_selected_siblings(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo(
                "提示", "请先在左侧列表点选（或右键）一个应用，再查看它的同目录子进程。", parent=self.root
            )
            return
        key = self.row_to_key.get(sel[0])
        entry = self.apps.get(key) if key else None
        if not entry or not entry.exe_path or not os.path.isfile(entry.exe_path):
            messagebox.showinfo(
                "提示",
                "当前选中项尚未获取完整磁盘路径（仅快捷方式/运行中完整路径的应用支持同目录扫描）。",
                parent=self.root,
            )
            return
        self._open_siblings_for_entry(entry)

    def _open_siblings_for_entry(self, entry: AppEntry) -> None:
        def on_confirm(updates: dict[str, tuple[bool, str, str]]) -> None:
            for low, (checked, exe_name, full_p) in updates.items():
                if checked:
                    if low not in self.apps:
                        self.apps[low] = AppEntry(
                            exe=exe_name,
                            display_name=exe_name[:-4],
                            exe_path=full_p,
                            sources={"同目录子进程"},
                        )
                    self.selected_keys[low] = self.apps[low].exe
                    if full_p:
                        self.icon_cache.load_icon_for_entry(self.apps[low])
                else:
                    self.selected_keys.pop(low, None)
            self.refresh_table()
            self._after_selection_changed()

        SiblingExeDialog(self.root, self.theme_name, entry, self.selected_keys, on_confirm)

    def batch_select_visible(self, select: bool) -> None:
        visible = self._get_filtered_entries()
        if not visible:
            return
        if select and len(visible) > 25:
            if not messagebox.askyesno(
                "批量勾选确认",
                f"当前筛选结果共有 {len(visible)} 个应用，确定全部勾选走代理吗？",
                parent=self.root,
            ):
                return
        for entry in visible:
            if select:
                self.selected_keys[entry.key] = entry.exe
            else:
                self.selected_keys.pop(entry.key, None)
        self.refresh_table()
        self._after_selection_changed()

    def add_manual_exe(self) -> None:
        raw = self.manual_exe_var.get().strip()
        if not raw:
            return
        exe = os.path.basename(raw.strip('"'))
        if not exe.lower().endswith(".exe"):
            exe += ".exe"
        key = exe.lower()
        if key in PROXY_SELF_EXES:
            messagebox.showwarning(
                "防回环保护",
                f"{exe} 是代理客户端自身进程，已内置强制直连保护，请勿加入代理白名单（否则会造成流量回环死锁）。",
                parent=self.root,
            )
            self.manual_exe_var.set("")
            return
        if key not in self.apps:
            self.apps[key] = AppEntry(
                exe=exe,
                display_name=exe[:-4],
                sources={"手动添加"},
            )
        self.selected_keys[key] = self.apps[key].exe
        self.manual_exe_var.set("")
        self.refresh_table()
        self._after_selection_changed()
        self.status_var.set(f"➕ 已添加并勾选 {exe}")

    def browse_exe(self) -> None:
        file_path = filedialog.askopenfilename(
            title="选择需要走代理的可执行文件 (.exe)",
            filetypes=[("可执行文件", "*.exe"), ("所有文件", "*.*")],
        )
        if not file_path:
            return
        exe = os.path.basename(file_path)
        key = exe.lower()
        if key in PROXY_SELF_EXES:
            messagebox.showwarning(
                "防回环保护",
                f"{exe} 是代理客户端自身进程，已内置强制直连保护，请勿加入代理白名单（否则会造成流量回环死锁）。",
                parent=self.root,
            )
            return
        if key not in self.apps:
            self.apps[key] = AppEntry(
                exe=exe,
                display_name=exe[:-4],
                exe_path=file_path,
                sources={"手动选择"},
            )
        else:
            self.apps[key].exe_path = file_path
        self.icon_cache.load_icon_for_entry(self.apps[key])
        self.selected_keys[key] = self.apps[key].exe
        self.refresh_table()
        self._after_selection_changed()
        self.status_var.set(f"📂 已添加并勾选 {exe}")

    def clear_all(self) -> None:
        if not self.selected_keys:
            return
        if messagebox.askyesno(
            "确认清空", "确定清空所有已勾选的应用吗？", parent=self.root
        ):
            self.selected_keys.clear()
            self.refresh_table()
            self._after_selection_changed()

    def tray_hot_reload(self) -> None:
        """托盘右键「立即热更新到 FlClash」：显式使用与界面一致的 main_config_path 并走统一预检入口。"""
        custom_cfg = (self.settings.get("main_config_path") or "").strip()
        self.save_and_apply(silent=True, custom_config_path=custom_cfg)

    def save_and_apply(
        self,
        silent: bool = False,
        *,
        proxy_all: bool | None = None,
        custom_config_path: str | None = None,
    ) -> None:
        prev_saved_keys = set(self.saved_keys.keys())
        prev_proxy_all = self.proxy_all
        exes = [e for e in self.selected_keys.values() if e.lower() not in PROXY_SELF_EXES]
        custom_cfg = (
            (self.settings.get("main_config_path") or "").strip()
            if custom_config_path is None
            else custom_config_path.strip()
        )
        cfg_path = resolve_per_app_config_file(custom_cfg)
        try:
            save_selected_rules(RULES_FILE, exes)
            updated_yaml, profile_sync_errors = sync_per_app_config(
                exes,
                config_path=cfg_path,
                proxy_all=proxy_all,
                strict_markers=bool(custom_cfg),
            )
            fallback = APP_PROXY_FALLBACK.search(updated_yaml)
            self.proxy_all = fallback is not None and fallback["target"] == "Proxy"
            self.saved_keys = dict(self.selected_keys)
        except Exception as exc:
            if not silent:
                messagebox.showerror("保存失败", f"无法写入配置文件:\n{exc}", parent=self.root)
            else:
                self.status_var.set(f"⚠️ 保存失败：{exc}")
            return

        new_saved_keys = set(self.selected_keys.keys())
        changed_exes = prev_saved_keys ^ new_saved_keys
        mode_changed = self.proxy_all != prev_proxy_all

        self._update_save_button_state()
        self._update_proxy_mode_controls()

        ok, msg, _ = hot_reload_config(
            updated_yaml,
            config_path=cfg_path,
            api_url=self.settings.get("api_url", DEFAULT_API_URL),
            secret=self.settings.get("secret", ""),
            default_node=self.settings.get("default_proxy_node", ""),
            confirm_callback=None if silent else self._confirm_preflight_mismatch,
            close_processes=changed_exes,
            close_non_whitelist=new_saved_keys if mode_changed else None,
            current_whitelist=new_saved_keys,
            proxy_all=self.proxy_all,
        )
        prefix = "✅" if (ok and not profile_sync_errors) else "⚠️"
        mode = "全部应用代理" if self.proxy_all else "白名单代理"
        sync_warn = ""
        if profile_sync_errors:
            err_items = "、".join(f"{fname} ({reason})" for fname, reason in profile_sync_errors)
            sync_warn = f"；profiles 同步失败: {err_items}"
        self.status_var.set(
            f"{prefix} 已保存{mode}（{cfg_path.name}，白名单 {len(exes)} 项）；{msg}{sync_warn}"
        )
        self._start_env_poll()

    def _on_hide_min_toggle(self) -> None:
        self.settings["hide_on_minimize"] = bool(self.hide_on_min_var.get())
        save_ui_settings(self.settings)

    def _on_root_unmap(self, event: tk.Event) -> None:
        if event.widget is not self.root or self._closed:
            return
        if self.hide_on_min_var.get() and self.root.state() == "iconic":
            self.root.after(10, self.hide_to_tray)

    def on_window_close_button(self) -> None:
        """点击右上角关闭按钮（X）时隐藏到系统托盘，不退出程序且不弹窗打断未保存更改。"""
        self.hide_to_tray(from_close=True)

    def hide_to_tray(self, from_close: bool = False) -> None:
        if self._closed:
            return
        if not self.tray_icon.active and not self.tray_icon.start():
            # 托盘不可用时退回普通最小化，避免窗口丢失
            self.root.iconify()
            return
        self.root.withdraw()
        if from_close:
            if not self._close_tip_shown:
                self._close_tip_shown = True
                self._tray_tip_shown = True
                self.tray_icon.show_balloon(
                    "FlClash 分应用代理管理器",
                    "程序仍在后台运行，右键托盘图标可退出",
                )
        elif not self._tray_tip_shown:
            self._tray_tip_shown = True
            self.tray_icon.show_balloon(
                "FlClash 分应用代理管理器",
                "已隐藏到系统托盘（任务栏图标已隐藏），单击托盘图标即可恢复窗口。",
            )

    def restore_from_tray(self) -> None:
        if self._closed:
            return
        try:
            self.root.deiconify()
            self.root.state("normal")
            self.root.update_idletasks()
            hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id()) or self.root.winfo_id()
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            try:
                win32gui.SetForegroundWindow(hwnd)
            except Exception:
                pass
            # 短暂置顶脉冲，确保从后台/托盘/任务栏最小化均可可靠拉到最前
            self.root.attributes("-topmost", True)
            self.root.lift()
            self.root.focus_force()
            self.root.after(80, lambda: not self._closed and self.root.attributes("-topmost", False))
        except Exception:
            pass

    def quit_app(self) -> None:
        self.on_close()

    def on_close(self) -> None:
        if self._is_dirty():
            if not self.root.winfo_viewable():
                self.restore_from_tray()
            res = messagebox.askyesnocancel(
                "未保存更改",
                "你有尚未保存的勾选修改，退出前要保存并应用到 FlClash 吗？",
                parent=self.root,
            )
            if res is None:
                return
            if res is True:
                self.save_and_apply()

        self._closed = True
        try:
            if self.root.winfo_viewable() and self.root.state() == "normal":
                self.settings["geometry"] = self.root.geometry()
            save_ui_settings(self.settings)
        except Exception:
            pass
        try:
            self.tray_icon.stop()
        except Exception:
            pass
        self.root.destroy()


def main() -> None:
    set_app_user_model_id()
    guard = SingleInstanceGuard()
    if not guard.acquire_or_wake_existing():
        sys.exit(0)

    dpi_scale = enable_dpi_awareness()
    root = tk.Tk()
    app = AppProxyManagerUI(root, dpi_scale=dpi_scale)
    guard.start_listener(lambda: app._ui_queue.put(app.restore_from_tray))
    try:
        root.mainloop()
    finally:
        guard.release()


if __name__ == "__main__":
    main()
