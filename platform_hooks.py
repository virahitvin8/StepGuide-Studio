"""Cross-platform OS hooks for active window detection, window enumeration, and screen capture."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from typing import Optional

import mss
from PIL import Image, ImageGrab

# Universal application name normalization rules (checked against process/class name first)
_APP_RULES: tuple[tuple[tuple[str, ...], str], ...] = (
    (("msedge", "microsoft-edge", "microsoft edge"), "Microsoft Edge"),
    (("brave-browser", "brave"), "Brave"),
    (("vivaldi",), "Vivaldi"),
    (("opera",), "Opera"),
    (("chromium",), "Chromium"),
    (("google-chrome", "google chrome", "chrome"), "Google Chrome"),
    (("firefox", "navigator"), "Firefox"),
    (("safari",), "Safari"),
    (("vscode", "visual studio code", "code-oss", "codium"), "VS Code"),
    (("pycharm",), "PyCharm"),
    (("intellij", "idea"), "IntelliJ IDEA"),
    (("sublime_text", "sublime"), "Sublime Text"),
    (("libreoffice", "soffice"), "LibreOffice"),
    (("winword", "microsoft word"), "Microsoft Word"),
    (("excel", "microsoft excel"), "Microsoft Excel"),
    (("powerpnt", "microsoft powerpoint"), "Microsoft PowerPoint"),
    (("onenote",), "Microsoft OneNote"),
    (("outlook",), "Microsoft Outlook"),
    (("ms-teams", "teams"), "Microsoft Teams"),
    (("slack",), "Slack"),
    (("discord",), "Discord"),
    (("zoom",), "Zoom"),
    (("notion",), "Notion"),
    (("figma",), "Figma"),
    (("obsidian",), "Obsidian"),
    (("postman",), "Postman"),
    (
        (
            "gnome-terminal",
            "konsole",
            "xfce4-terminal",
            "alacritty",
            "kitty",
            "wezterm",
            "terminator",
            "tilix",
            "iterm2",
            "iterm",
            "windowsterminal",
            "powershell",
            "pwsh",
            "terminal",
        ),
        "Terminal",
    ),
    (("nautilus", "dolphin", "thunar", "nemo", "pcmanfm", "finder", "explorer"), "File Manager"),
    (("notepad++",), "Notepad++"),
    (("notepad",), "Notepad"),
    (("textedit",), "TextEdit"),
    (("gimp",), "GIMP"),
    (("blender",), "Blender"),
    (("vlc",), "VLC"),
    (("spotify",), "Spotify"),
)

_X11_SKIP_WINDOW_TYPES = (
    "_NET_WM_WINDOW_TYPE_DOCK",
    "_NET_WM_WINDOW_TYPE_DESKTOP",
    "_NET_WM_WINDOW_TYPE_SPLASH",
    "_NET_WM_WINDOW_TYPE_TOOLTIP",
    "_NET_WM_WINDOW_TYPE_NOTIFICATION",
)

_WIN_SKIP_TITLES = frozenset(
    {"Program Manager", "Default IME", "MSCTFIME UI", "Windows Input Experience"}
)


def get_display_backend() -> str:
    """Return the current platform/display backend: windows, macos, wayland, x11, or unknown."""
    if sys.platform == "win32":
        return "windows"
    if sys.platform == "darwin":
        return "macos"
    session_type = os.environ.get("XDG_SESSION_TYPE", "").strip().lower()
    if session_type == "wayland" or os.environ.get("WAYLAND_DISPLAY"):
        return "wayland"
    if os.environ.get("DISPLAY"):
        return "x11"
    return "unknown"


def _normalize_win_id(win_id: str) -> str:
    """Normalize window identifiers (e.g., X11/Win32 hex IDs) for reliable comparison."""
    raw = str(win_id or "").strip().lower()
    if raw.startswith("0x"):
        try:
            return hex(int(raw, 16))
        except ValueError:
            return raw
    return raw


def normalize_app_name(raw_name: str, title: str = "") -> str:
    """Map a raw process, bundle, or WM_CLASS name to a clean universal application name."""
    cleaned = os.path.basename(str(raw_name or "").strip())
    for suffix in (".exe", ".EXE", ".app", ".APP"):
        if cleaned.endswith(suffix):
            cleaned = cleaned[: -len(suffix)]
            break

    low_raw = cleaned.lower()
    for needles, label in _APP_RULES:
        for needle in needles:
            if low_raw == needle or needle in low_raw:
                return label

    # Exact short executable names that would be ambiguous as substring matches
    if low_raw in ("code", "wt", "cmd"):
        return {"code": "VS Code", "wt": "Terminal", "cmd": "Terminal"}[low_raw]

    if cleaned:
        if "-" in cleaned and cleaned.islower():
            return " ".join(part.capitalize() for part in cleaned.split("-") if part)
        if cleaned.islower():
            return cleaned.capitalize()
        return cleaned

    low_title = str(title or "").lower()
    for needles, label in _APP_RULES[:9]:  # Browser title suffix fallback when raw_name is empty
        if any(needle in low_title for needle in needles):
            return label
    return "Desktop"


def _unescape_xprop_value(val: str) -> str:
    """Unescape quotes and backslashes inside an xprop quoted string."""
    return val.replace('\\"', '"').replace("\\\\", "\\")


def _parse_xprop_window_props(xprop_out: str) -> tuple[str, str, str]:
    """Extract (title, wm_class, raw_output) from `xprop -id ...` output."""
    net_match = re.search(r'_NET_WM_NAME\([^)]+\)\s*=\s*"((?:[^"\\]|\\.)*)"', xprop_out)
    wm_match = re.search(r'WM_NAME\([^)]+\)\s*=\s*"((?:[^"\\]|\\.)*)"', xprop_out)
    raw_title = (net_match or wm_match).group(1) if (net_match or wm_match) else ""
    title = _unescape_xprop_value(raw_title)

    class_match = re.search(
        r'WM_CLASS\([^)]+\)\s*=\s*"((?:[^"\\]|\\.)*)"\s*,\s*"((?:[^"\\]|\\.)*)"',
        xprop_out,
    )
    if class_match:
        wm_class = _unescape_xprop_value(class_match.group(2) or class_match.group(1))
    else:
        single_class = re.search(r'WM_CLASS\([^)]+\)\s*=\s*"((?:[^"\\]|\\.)*)"', xprop_out)
        wm_class = _unescape_xprop_value(single_class.group(1)) if single_class else ""
    return title, wm_class, xprop_out


def _x11_read_window(win_id: str) -> Optional[dict[str, str]]:
    """Query X11 properties for a single window ID via xprop."""
    norm_id = _normalize_win_id(win_id)
    if not norm_id or norm_id == "0x0":
        return None
    try:
        out = subprocess.check_output(
            ["xprop", "-id", norm_id, "_NET_WM_NAME", "WM_NAME", "WM_CLASS", "_NET_WM_WINDOW_TYPE"],
            stderr=subprocess.DEVNULL,
            text=True,
            timeout=0.4,
        )
    except Exception:
        return None

    if any(skip_type in out for skip_type in _X11_SKIP_WINDOW_TYPES):
        return None
    title, wm_class, _ = _parse_xprop_window_props(out)
    return {
        "app": normalize_app_name(wm_class, title),
        "title": title,
        "win_id": norm_id,
    }


def _get_active_window_windows() -> dict[str, str]:
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    hwnd = user32.GetForegroundWindow()
    if not hwnd:
        return {"app": "Desktop", "title": "", "win_id": ""}

    length = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(max(1, length + 1))
    user32.GetWindowTextW(hwnd, buf, len(buf))
    title = buf.value

    pid = wintypes.DWORD(0)
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    proc_name = ""
    if pid.value:
        hproc = kernel32.OpenProcess(0x1000, False, pid.value)  # PROCESS_QUERY_LIMITED_INFORMATION
        if hproc:
            try:
                path_buf = ctypes.create_unicode_buffer(1024)
                size = wintypes.DWORD(len(path_buf))
                if kernel32.QueryFullProcessImageNameW(hproc, 0, path_buf, ctypes.byref(size)):
                    proc_name = os.path.basename(path_buf.value)
            finally:
                kernel32.CloseHandle(hproc)

    return {
        "app": normalize_app_name(proc_name, title),
        "title": title,
        "win_id": f"0x{hwnd:x}",
    }


def _list_windows_windows() -> list[dict[str, str]]:
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    gwl_exstyle = -20
    ws_ex_toolwindow = 0x00000080
    ws_ex_appwindow = 0x00040000

    results: list[dict[str, str]] = []
    enum_proc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def _callback(hwnd: int, _lparam: int) -> bool:
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return True
        exstyle = user32.GetWindowLongW(hwnd, gwl_exstyle)
        if (exstyle & ws_ex_toolwindow) and not (exstyle & ws_ex_appwindow):
            return True

        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        title = buf.value.strip()
        if not title or title in _WIN_SKIP_TITLES:
            return True

        pid = wintypes.DWORD(0)
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        proc_name = ""
        if pid.value:
            hproc = kernel32.OpenProcess(0x1000, False, pid.value)
            if hproc:
                try:
                    path_buf = ctypes.create_unicode_buffer(1024)
                    size = wintypes.DWORD(len(path_buf))
                    if kernel32.QueryFullProcessImageNameW(hproc, 0, path_buf, ctypes.byref(size)):
                        proc_name = os.path.basename(path_buf.value)
                finally:
                    kernel32.CloseHandle(hproc)

        results.append(
            {
                "app": normalize_app_name(proc_name, title),
                "title": title,
                "win_id": f"0x{hwnd:x}",
            }
        )
        return True

    user32.EnumWindows(enum_proc(_callback), 0)
    return results


def _get_active_window_macos() -> dict[str, str]:
    # Prefer AppKit + Quartz if PyObjC is installed for fast in-process inspection
    try:
        from AppKit import NSWorkspace  # type: ignore
        import Quartz  # type: ignore

        front = NSWorkspace.sharedWorkspace().frontmostApplication()
        if front is not None:
            pid = int(front.processIdentifier())
            raw_app = str(front.localizedName() or "")
            title = ""
            win_id = f"pid:{pid}"
            opts = Quartz.kCGWindowListOptionOnScreenOnly | Quartz.kCGWindowListExcludeDesktopElements
            win_list = Quartz.CGWindowListCopyWindowInfo(opts, Quartz.kCGNullWindowID) or []
            for w in win_list:
                if int(w.get("kCGWindowOwnerPID", -1)) == pid and int(w.get("kCGWindowLayer", 0)) == 0:
                    title = str(w.get("kCGWindowName") or "")
                    if w.get("kCGWindowNumber") is not None:
                        win_id = str(w.get("kCGWindowNumber"))
                    break
            return {
                "app": normalize_app_name(raw_app, title),
                "title": title,
                "win_id": win_id,
            }
    except Exception:
        pass

    # AppleScript fallback (works out-of-the-box on macOS)
    script = (
        'tell application "System Events"\n'
        "    set fp to first application process whose frontmost is true\n"
        "    set appName to name of fp\n"
        "    set appPid to unix id of fp\n"
        '    set winTitle to ""\n'
        "    try\n"
        "        set winTitle to name of front window of fp\n"
        "    end try\n"
        "    return appName & linefeed & appPid & linefeed & winTitle\n"
        "end tell"
    )
    out = subprocess.check_output(["osascript", "-e", script], stderr=subprocess.DEVNULL, text=True, timeout=0.8)
    lines = out.splitlines()
    raw_app = lines[0].strip() if len(lines) > 0 else ""
    pid_str = lines[1].strip() if len(lines) > 1 else ""
    title = lines[2].strip() if len(lines) > 2 else ""
    return {
        "app": normalize_app_name(raw_app, title),
        "title": title,
        "win_id": f"pid:{pid_str}" if pid_str else "",
    }


def _list_windows_macos() -> list[dict[str, str]]:
    try:
        import Quartz  # type: ignore

        opts = Quartz.kCGWindowListOptionOnScreenOnly | Quartz.kCGWindowListExcludeDesktopElements
        win_list = Quartz.CGWindowListCopyWindowInfo(opts, Quartz.kCGNullWindowID) or []
        results: list[dict[str, str]] = []
        for w in win_list:
            if int(w.get("kCGWindowLayer", 0)) != 0:
                continue
            owner = str(w.get("kCGWindowOwnerName") or "").strip()
            title = str(w.get("kCGWindowName") or "").strip()
            if not owner or not title:
                continue
            win_id = str(w.get("kCGWindowNumber") or "")
            results.append(
                {
                    "app": normalize_app_name(owner, title),
                    "title": title,
                    "win_id": win_id,
                }
            )
        if results:
            return results
    except Exception:
        pass

    script = (
        'tell application "System Events"\n'
        '    set outLines to ""\n'
        "    repeat with proc in (every application process whose background only is false)\n"
        "        set appName to name of proc\n"
        "        set appPid to unix id of proc\n"
        "        try\n"
        "            repeat with w in (every window of proc)\n"
        "                set wTitle to name of w\n"
        '                if wTitle is not "" then\n'
        '                    set outLines to outLines & appName & "\\t" & appPid & "\\t" & wTitle & linefeed\n'
        "                end if\n"
        "            end repeat\n"
        "        end try\n"
        "    end repeat\n"
        "    return outLines\n"
        "end tell"
    )
    try:
        out = subprocess.check_output(
            ["osascript", "-e", script], stderr=subprocess.DEVNULL, text=True, timeout=1.5
        )
    except Exception:
        return []

    results = []
    for line in out.splitlines():
        parts = line.split("\t", 2)
        if len(parts) == 3:
            raw_app, pid_str, title = (p.strip() for p in parts)
            if title:
                results.append(
                    {
                        "app": normalize_app_name(raw_app, title),
                        "title": title,
                        "win_id": f"pid:{pid_str}" if pid_str else "",
                    }
                )
    return results


def _get_active_window_x11() -> Optional[dict[str, str]]:
    if not shutil.which("xprop"):
        return None
    try:
        root_out = subprocess.check_output(
            ["xprop", "-root", "_NET_ACTIVE_WINDOW"],
            stderr=subprocess.DEVNULL,
            text=True,
            timeout=0.4,
        )
    except Exception:
        return None
    match = re.search(r"0x[0-9a-fA-F]+", root_out)
    if not match or _normalize_win_id(match.group(0)) == "0x0":
        return None
    return _x11_read_window(match.group(0))


def _list_windows_x11() -> list[dict[str, str]]:
    if shutil.which("xprop"):
        try:
            root_out = subprocess.check_output(
                ["xprop", "-root", "_NET_CLIENT_LIST"],
                stderr=subprocess.DEVNULL,
                text=True,
                timeout=0.5,
            )
            win_ids = re.findall(r"0x[0-9a-fA-F]+", root_out)
            results: list[dict[str, str]] = []
            seen: set[str] = set()
            for wid in win_ids:
                norm_id = _normalize_win_id(wid)
                if norm_id in seen or norm_id == "0x0":
                    continue
                seen.add(norm_id)
                info = _x11_read_window(norm_id)
                if info and info["title"].strip():
                    results.append(info)
            if results:
                return results
        except Exception:
            pass

    if shutil.which("wmctrl"):
        try:
            out = subprocess.check_output(["wmctrl", "-l", "-x"], stderr=subprocess.DEVNULL, text=True, timeout=0.6)
            results = []
            for line in out.splitlines():
                parts = line.split(None, 4)
                if len(parts) >= 5:
                    wid, _desk, wm_class, _host, title = parts
                    raw_cls = wm_class.split(".")[-1]
                    results.append(
                        {
                            "app": normalize_app_name(raw_cls, title),
                            "title": title.strip(),
                            "win_id": _normalize_win_id(wid),
                        }
                    )
            return results
        except Exception:
            pass
    return []


def _find_sway_focused(node: dict) -> Optional[dict]:
    if node.get("focused") and (node.get("app_id") or node.get("window_properties")):
        return node
    for child in node.get("nodes", []) + node.get("floating_nodes", []):
        found = _find_sway_focused(child)
        if found:
            return found
    return None


def _collect_sway_windows(node: dict, out: list[dict[str, str]]) -> None:
    app_id = node.get("app_id") or (node.get("window_properties") or {}).get("class") or ""
    title = (node.get("name") or "").strip()
    if app_id and title and node.get("type") in ("con", "floating_con"):
        out.append(
            {
                "app": normalize_app_name(str(app_id), title),
                "title": title,
                "win_id": str(node.get("id") or ""),
            }
        )
    for child in node.get("nodes", []) + node.get("floating_nodes", []):
        _collect_sway_windows(child, out)


def _get_active_window_wayland() -> Optional[dict[str, str]]:
    if shutil.which("hyprctl"):
        try:
            raw = subprocess.check_output(
                ["hyprctl", "activewindow", "-j"], stderr=subprocess.DEVNULL, text=True, timeout=0.4
            )
            data = json.loads(raw)
            if isinstance(data, dict) and data.get("address"):
                title = str(data.get("title") or "")
                cls = str(data.get("class") or data.get("initialClass") or "")
                return {
                    "app": normalize_app_name(cls, title),
                    "title": title,
                    "win_id": _normalize_win_id(str(data["address"])),
                }
        except Exception:
            pass

    if shutil.which("swaymsg"):
        try:
            raw = subprocess.check_output(
                ["swaymsg", "-t", "get_tree"], stderr=subprocess.DEVNULL, text=True, timeout=0.5
            )
            tree = json.loads(raw)
            focused = _find_sway_focused(tree)
            if focused:
                app_id = focused.get("app_id") or (focused.get("window_properties") or {}).get("class") or ""
                title = str(focused.get("name") or "")
                return {
                    "app": normalize_app_name(str(app_id), title),
                    "title": title,
                    "win_id": str(focused.get("id") or ""),
                }
        except Exception:
            pass

    # Fallback to XWayland if DISPLAY is available
    if os.environ.get("DISPLAY"):
        return _get_active_window_x11()
    return None


def _list_windows_wayland() -> list[dict[str, str]]:
    if shutil.which("hyprctl"):
        try:
            raw = subprocess.check_output(
                ["hyprctl", "clients", "-j"], stderr=subprocess.DEVNULL, text=True, timeout=0.5
            )
            clients = json.loads(raw)
            results = []
            for c in clients if isinstance(clients, list) else []:
                title = str(c.get("title") or "").strip()
                cls = str(c.get("class") or c.get("initialClass") or "")
                addr = str(c.get("address") or "")
                if title and addr:
                    results.append(
                        {
                            "app": normalize_app_name(cls, title),
                            "title": title,
                            "win_id": _normalize_win_id(addr),
                        }
                    )
            if results:
                return results
        except Exception:
            pass

    if shutil.which("swaymsg"):
        try:
            raw = subprocess.check_output(
                ["swaymsg", "-t", "get_tree"], stderr=subprocess.DEVNULL, text=True, timeout=0.5
            )
            results: list[dict[str, str]] = []
            _collect_sway_windows(json.loads(raw), results)
            if results:
                return results
        except Exception:
            pass

    if os.environ.get("DISPLAY"):
        return _list_windows_x11()
    return []


def get_active_window_info() -> dict[str, str]:
    """Return {"app": str, "title": str, "win_id": str} for the focused window, safely on all platforms."""
    fallback = {"app": "Desktop", "title": "", "win_id": ""}
    try:
        backend = get_display_backend()
        if backend == "windows":
            return _get_active_window_windows()
        if backend == "macos":
            return _get_active_window_macos()
        if backend == "wayland":
            return _get_active_window_wayland() or fallback
        if backend == "x11":
            return _get_active_window_x11() or fallback
    except Exception:
        pass
    return fallback


def list_open_windows() -> list[dict[str, str]]:
    """Return a list of open windows as {"app": str, "title": str, "win_id": str}."""
    try:
        backend = get_display_backend()
        if backend == "windows":
            return _list_windows_windows()
        if backend == "macos":
            return _list_windows_macos()
        if backend == "wayland":
            return _list_windows_wayland()
        if backend == "x11":
            return _list_windows_x11()
    except Exception:
        pass
    return []


def _capture_with_cli_tools() -> Optional[Image.Image]:
    """Fallback screen capture using OS screenshot utilities (Wayland/macOS/X11)."""
    fd, tmp_path = tempfile.mkstemp(prefix="stepguide_cap_", suffix=".png")
    os.close(fd)
    try:
        commands: list[list[str]] = []
        if sys.platform == "darwin":
            commands.append(["screencapture", "-x", tmp_path])
        else:
            commands.extend(
                [
                    ["grim", tmp_path],
                    ["spectacle", "-b", "-n", "-f", "-o", tmp_path],
                    ["gnome-screenshot", "-f", tmp_path],
                    ["scrot", tmp_path],
                ]
            )

        for cmd in commands:
            if not shutil.which(cmd[0]):
                continue
            try:
                subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=4.0)
                if os.path.exists(tmp_path) and os.path.getsize(tmp_path) > 0:
                    with Image.open(tmp_path) as img:
                        return img.convert("RGB")
            except Exception:
                continue
    finally:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass
    return None


def capture_monitor_at(x: Optional[int] = None, y: Optional[int] = None) -> tuple[Image.Image, int, int]:
    """Capture the monitor containing (x, y) without any overlay, returning (PIL.Image, offset_x, offset_y)."""
    mss_factory = getattr(mss, "MSS", mss.mss)
    last_err: Optional[Exception] = None
    try:
        with mss_factory() as sct:
            monitors = sct.monitors[1:] or [sct.monitors[0]]
            chosen = monitors[0]
            if x is not None and y is not None:
                for mon in monitors:
                    if (
                        mon["left"] <= x < mon["left"] + mon["width"]
                        and mon["top"] <= y < mon["top"] + mon["height"]
                    ):
                        chosen = mon
                        break
            raw = sct.grab(chosen)
            img = Image.frombytes("RGB", raw.size, raw.bgra, "raw", "BGRX")
            return img, int(chosen["left"]), int(chosen["top"])
    except Exception as exc:
        last_err = exc

    # Wayland / restricted-session fallback
    cli_img = _capture_with_cli_tools()
    if cli_img is not None:
        return cli_img, 0, 0

    if sys.platform == "win32":
        try:
            return ImageGrab.grab(all_screens=True).convert("RGB"), 0, 0
        except Exception as exc:
            last_err = exc

    raise RuntimeError(f"Unable to capture screen: {last_err}")
