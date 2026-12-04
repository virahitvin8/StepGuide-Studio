"""StepGuide Studio — Universal Desktop Step-by-Step Annotated Guide & SOP Builder."""

from __future__ import annotations

import ctypes
import ctypes.util
import io
import json
import math
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk
from typing import Callable, Optional

from PIL import Image, ImageTk
try:
    from PIL import _tkinter_finder as _pil_tk_finder  # noqa: F401  # Ensure PyInstaller bundles PIL._tkinter_finder
except ImportError:
    _pil_tk_finder = None

from capture import GlobalStepListener, is_window_match, render_annotated_image
from exporter import export_docx, export_html, export_markdown, export_pdf, export_pptx
from platform_hooks import _normalize_win_id, get_active_window_info, list_open_windows
from stylus_engine import (
    auto_detect_and_mark,
    recognize_single_stroke,
    recognize_stroke_group,
)
from updater import check_for_updates, download_and_apply_update, is_frozen
from version import __version__
from video_engine import (
    ScreenVideoRecorder,
    build_default_segments,
    render_segment_preview,
    render_video,
)


APP_NAME = "StepGuide Studio"

if getattr(sys, "frozen", False):
    BUNDLE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
    _exec_dir = os.path.dirname(os.path.abspath(sys.executable))
    _home_work_root = os.path.join(os.path.expanduser("~"), "StepGuideStudio")
    _in_appimage = bool(os.environ.get("APPIMAGE") or os.environ.get("APPDIR"))
    _is_bin_dir = (
        os.path.basename(_exec_dir) == "bin"
        or _exec_dir.startswith(("/tmp/", "/var/tmp/", "/usr/", "/bin", "/opt/"))
    )
    WORK_ROOT = _exec_dir if (not _in_appimage and not _is_bin_dir and os.access(_exec_dir, os.W_OK)) else _home_work_root
else:
    BUNDLE_DIR = os.path.dirname(os.path.abspath(__file__))
    WORK_ROOT = BUNDLE_DIR

ASSETS_DIR = os.path.join(BUNDLE_DIR, "assets")
PROJECTS_ROOT = os.path.join(WORK_ROOT, "projects")
EXPORTS_ROOT = os.path.join(WORK_ROOT, "exports")

UI_FONT = "Segoe UI" if sys.platform.startswith("win") else ("Helvetica Neue" if sys.platform == "darwin" else "DejaVu Sans")

ANNOTATION_TOOLS = [
    ("Pen", "stylus"),
    ("# Box", "numbered_box"),
    ("Box", "box"),
    ("Circle", "circle"),
    ("Shape", "shape"),
    ("Arrow", "arrow"),
    ("Cursor", "cursor"),
    ("Hand", "hand"),
    ("123", "badge"),
    ("Text", "callout"),
    ("Click", "click"),
    ("Blur", "blur"),
    ("Crop", "crop"),
    ("Zoom", "zoom"),
]

SHAPE_OPTIONS = [
    ("Rounded Box", "rounded_box"),
    ("Triangle", "triangle"),
    ("Diamond", "diamond"),
    ("Star", "star"),
    ("Check", "check"),
    ("Cross", "cross"),
    ("Line", "line"),
]

COLOR_SWATCHES = [
    ("Coral Red", "#E53935"),
    ("Orange", "#FF5722"),
    ("Amber", "#F59E0B"),
    ("Green", "#16A34A"),
    ("Cyan", "#06B6D4"),
    ("Blue", "#2563EB"),
    ("Violet", "#8B5CF6"),
    ("Pink", "#EC4899"),
]


def _asset_path(filename: str) -> str:
    return os.path.join(ASSETS_DIR, filename)


def _settings_file_path() -> str:
    """Return cross-platform path for user settings JSON."""
    if sys.platform.startswith("win"):
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
        cfg_dir = os.path.join(base, "StepGuideStudio")
    else:
        cfg_dir = os.path.join(os.path.expanduser("~"), ".config", "stepguide-studio")
    try:
        os.makedirs(cfg_dir, exist_ok=True)
        return os.path.join(cfg_dir, "settings.json")
    except OSError:
        return os.path.join(WORK_ROOT, "settings.json")


def _load_user_settings() -> dict:
    defaults = {"auto_update": True}
    path = _settings_file_path()
    if not os.path.exists(path):
        return defaults
    try:
        with open(path, "r", encoding="utf-8") as fh:
            loaded = json.load(fh)
        if isinstance(loaded, dict):
            defaults.update(loaded)
    except Exception:
        pass
    return defaults


def _save_user_settings(settings: dict) -> None:
    path = _settings_file_path()
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(settings, fh, indent=2)
    except Exception:
        pass


def _enable_linux_x11_threads() -> None:
    """Initialize Xlib thread safety before Tk and pynput/mss share the X11 display."""
    if not sys.platform.startswith("linux"):
        return
    try:
        lib_name = ctypes.util.find_library("X11") or "libX11.so.6"
        x11 = ctypes.CDLL(lib_name)
        if hasattr(x11, "XInitThreads"):
            x11.XInitThreads()
    except Exception:
        pass


def _recovery_file_path() -> str:
    """Return path for crash-recovery metadata JSON."""
    if sys.platform.startswith("win"):
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
        cfg_dir = os.path.join(base, "StepGuideStudio")
    else:
        cfg_dir = os.path.join(os.path.expanduser("~"), ".config", "stepguide-studio")
    try:
        os.makedirs(cfg_dir, exist_ok=True)
        return os.path.join(cfg_dir, "recovery.json")
    except OSError:
        return os.path.join(WORK_ROOT, "recovery.json")


def _write_json_atomic(path: str, payload: dict) -> None:
    """Write JSON payload atomically via a temporary file and os.replace."""
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    tmp_path = f"{path}.tmp.{os.getpid()}"
    with open(tmp_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, indent=2)
    os.replace(tmp_path, path)


def _load_recovery_state() -> dict:
    path = _recovery_file_path()
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _apply_window_icon(
    win: tk.Misc,
    icon_photo: Optional[ImageTk.PhotoImage],
    is_root: bool = False,
) -> None:
    """Apply the StepGuide Studio icon cross-platform (root iconphoto + Windows .ico)."""
    # Only set global default iconphoto on root; child Toplevels inherit it automatically
    # without re-uploading _NET_WM_ICON during X11 Toplevel construction.
    if icon_photo is not None and is_root:
        try:
            win.iconphoto(True, icon_photo)
        except tk.TclError:
            pass
    if sys.platform.startswith("win"):
        ico = _asset_path("logo.ico")
        if os.path.exists(ico):
            try:
                win.iconbitmap(ico)
            except tk.TclError:
                pass


_HICOLOR_ICON_SIZES = (256, 128, 64, 48, 32)
# Must match install.sh / the AppImage .desktop so the menu only ever holds one entry.
_LINUX_ICON_NAME = "stepguide-studio"


def _write_bytes_if_changed(path: str, payload: bytes) -> bool:
    """Write payload to path only when the bytes differ; return True when written."""
    try:
        with open(path, "rb") as fh:
            if fh.read() == payload:
                return False
    except OSError:
        pass
    with open(path, "wb") as fh:
        fh.write(payload)
    return True


def install_linux_desktop_icons() -> None:
    """Register a Linux .desktop entry plus hicolor icons so launchers show the real logo.

    A bare PyInstaller binary has no desktop entry, so Linux docks (GNOME, COSMIC, KDE)
    have nothing to resolve the window to and fall back to a generic placeholder icon.
    Writing the entry into the user's XDG data dir makes the taskbar, Alt-Tab switcher and
    app grid pick up assets/logo.png. StartupWMClass is set to StepGuideStudio to match
    the WM_CLASS set in main(), and the Exec path is rewritten on every launch so moving
    the tarball binary keeps the launcher working.
    """
    if sys.platform != "linux" or not getattr(sys, "frozen", False):
        return
    if os.environ.get("APPDIR"):
        return  # AppImage ships its own entry; its mount path changes on every run.

    exec_path = os.path.abspath(sys.executable)
    if exec_path.startswith(("/tmp/", "/var/tmp/")):
        return  # Onefile temp extraction path would produce a dead launcher.

    data_home = os.environ.get("XDG_DATA_HOME") or os.path.join(
        os.path.expanduser("~"), ".local", "share"
    )
    apps_dir = os.path.join(data_home, "applications")
    icon_root = os.path.join(data_home, "icons", "hicolor")

    entry = (
        "[Desktop Entry]\n"
        "Type=Application\n"
        "Version=1.0\n"
        "Name=StepGuide Studio\n"
        "GenericName=Desktop Step-by-Step Guide Recorder\n"
        "Comment=Capture clicks and screenshots into annotated PDF, DOCX, HTML, and MP4 guides\n"
        f'Exec="{exec_path}"\n'
        f"Icon={_LINUX_ICON_NAME}\n"
        "Terminal=false\n"
        "StartupNotify=true\n"
        "StartupWMClass=StepGuideStudio\n"
        "Categories=Office;Utility;Documentation;\n"
        "Keywords=guide;tutorial;walkthrough;sop;screenshot;\n"
    )
    try:
        os.makedirs(apps_dir, exist_ok=True)
        _write_bytes_if_changed(
            os.path.join(apps_dir, f"{_LINUX_ICON_NAME}.desktop"), entry.encode("utf-8")
        )
    except OSError:
        pass

    logo_png = _asset_path("logo.png")
    if os.path.exists(logo_png):
        try:
            with Image.open(logo_png) as src:
                base = src.convert("RGBA")
                for size in _HICOLOR_ICON_SIZES:
                    icon_dir = os.path.join(icon_root, f"{size}x{size}", "apps")
                    os.makedirs(icon_dir, exist_ok=True)
                    buf = io.BytesIO()
                    base.resize((size, size), Image.Resampling.LANCZOS).save(buf, format="PNG")
                    _write_bytes_if_changed(
                        os.path.join(icon_dir, f"{_LINUX_ICON_NAME}.png"), buf.getvalue()
                    )
        except Exception:
            pass

    logo_svg = _asset_path("logo.svg")
    if os.path.exists(logo_svg):
        try:
            icon_dir = os.path.join(icon_root, "scalable", "apps")
            os.makedirs(icon_dir, exist_ok=True)
            with open(logo_svg, "rb") as fh:
                _write_bytes_if_changed(
                    os.path.join(icon_dir, f"{_LINUX_ICON_NAME}.svg"), fh.read()
                )
        except OSError:
            pass

    # Refresh the caches when the tools exist; both are optional and quiet failures are fine.
    for cmd in (
        ["gtk-update-icon-cache", "-q", "-t", "-f", icon_root],
        ["update-desktop-database", "-q", apps_dir],
    ):
        try:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=5)
        except Exception:
            pass


def _ensure_extension(path: str, ext: str) -> str:
    """Ensure path ends with the expected extension (e.g. '.pdf')."""
    if not path:
        return path
    clean_ext = ext if ext.startswith(".") else f".{ext}"
    if not path.lower().endswith(clean_ext.lower()):
        return f"{path}{clean_ext}"
    return path


def _verify_saved_files(paths: list[str]) -> list[str]:
    """Verify every exported file exists and is non-empty on disk; return absolute paths."""
    verified: list[str] = []
    for p in paths:
        abs_p = os.path.abspath(p)
        if not os.path.isfile(abs_p) or os.path.getsize(abs_p) <= 0:
            raise IOError(f"Export did not produce a valid file at:\n{abs_p}")
        verified.append(abs_p)
    return verified


def _open_file_cross_platform(path: str) -> None:
    """Open a file with the OS default viewer without blocking."""
    if sys.platform.startswith("win"):
        os.startfile(path)  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        subprocess.Popen(["xdg-open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def _export_single_step_to_path(
    step: dict,
    step_num: int,
    out_path: str,
    project_meta: Optional[dict] = None,
) -> str:
    """Export a single annotated step to PDF, DOCX, or an image file based on extension."""
    raw_path = step.get("raw_path", "")
    if not raw_path or not os.path.exists(raw_path):
        raise FileNotFoundError("This step does not have an image to save.")

    ext = os.path.splitext(out_path)[1].lower()
    if ext in (".pdf", ".docx"):
        meta = dict(project_meta or {})
        meta["title"] = step.get("title") or meta.get("title") or f"Step {step_num}"
        single_project = {"meta": meta, "steps": [step]}
        if ext == ".pdf":
            return export_pdf(single_project, out_path)
        return export_docx(single_project, out_path)

    rendered = render_annotated_image(raw_path, step.get("annotations", []), crop=step.get("crop"))
    if ext in (".jpg", ".jpeg"):
        rendered.convert("RGB").save(out_path, format="JPEG", quality=95)
    elif ext == ".webp":
        rendered.save(out_path, format="WEBP", quality=95)
    else:
        rendered.save(out_path, format="PNG")
    return out_path


def _save_step_as_dialog(
    step: dict,
    step_num: int,
    parent: tk.Misc,
    project_meta: Optional[dict] = None,
) -> Optional[str]:
    """Prompt for a destination path and save the step as PDF, Word (.docx), or an image."""
    raw_path = step.get("raw_path", "")
    if not raw_path or not os.path.exists(raw_path):
        messagebox.showwarning("No Screenshot", "This step does not have an image to save.", parent=parent)
        return None

    safe_title = "".join(c if c.isalnum() or c in " -_" else "_" for c in (step.get("title") or f"Step_{step_num}")).strip()
    initial_name = f"step_{step_num}_{safe_title[:36]}.pdf" if safe_title else f"step_{step_num}.pdf"

    out_path = filedialog.asksaveasfilename(
        parent=parent,
        title="Save Step As (PDF / Word / Image)",
        initialdir=EXPORTS_ROOT,
        initialfile=initial_name,
        defaultextension=".pdf",
        filetypes=[
            ("PDF Document", "*.pdf"),
            ("Word Document", "*.docx"),
            ("PNG Image", "*.png"),
            ("JPEG Image", "*.jpg *.jpeg"),
            ("WebP Image", "*.webp"),
            ("All files", "*.*"),
        ],
    )
    if not out_path:
        return None

    return _export_single_step_to_path(step, step_num, out_path, project_meta=project_meta)


class AnnotatedCanvasPane(tk.Frame):
    """Reusable annotation toolbar + interactive screenshot canvas shared by Studio and QuickAnnotateDialog."""

    def __init__(
        self,
        parent: tk.Misc,
        step_getter: Callable[[], Optional[dict]],
        step_number_getter: Callable[[], int],
        dialog_parent: tk.Misc,
        compact: bool = False,
        on_change: Optional[Callable[[], None]] = None,
    ) -> None:
        super().__init__(parent, bg="#CBD5E1")
        self._step_getter = step_getter
        self._step_number_getter = step_number_getter
        self._dialog_parent = dialog_parent
        self._on_change = on_change

        self.current_tool = tk.StringVar(value="numbered_box")
        self.current_color = tk.StringVar(value="#E53935")
        self.current_shape = tk.StringVar(value="Rounded Box")
        self.stroke_width_var = tk.StringVar(value="5px")
        self.glow_var = tk.BooleanVar(value=True)
        self.smart_pen_var = tk.BooleanVar(value=True)

        self._canvas_scale = 1.0
        self._zoom_factor = 1.0
        self._disp_size: tuple[int, int] = (1, 1)
        self._focus_nx = 0.5
        self._focus_ny = 0.5
        self._pending_anchor: Optional[tuple[float, float, float, float]] = None
        self._crop_ox = 0
        self._crop_oy = 0
        self._tk_photo: Optional[ImageTk.PhotoImage] = None
        self._drag_start: Optional[tuple[float, float]] = None
        self._drag_preview_id: Optional[int] = None
        self._stylus_canvas_pts: list[tuple[float, float]] = []
        self._stylus_preview_ids: list[int] = []
        self._pending_strokes: list[dict] = []
        self._smart_after_id: Optional[str] = None
        self._smart_seq = 0
        self._auto_mark_queue: queue.SimpleQueue = queue.SimpleQueue()
        self._auto_mark_poll_id: Optional[str] = None
        self._zoom_btn_var = tk.StringVar(value="Fit")

        self._build_toolbar(compact=compact)

        canvas_wrap = tk.Frame(self, bg="#334155")
        canvas_wrap.pack(fill="both", expand=True, padx=8, pady=8)
        canvas_wrap.rowconfigure(0, weight=1)
        canvas_wrap.columnconfigure(0, weight=1)

        self.canvas = tk.Canvas(canvas_wrap, bg="#334155", highlightthickness=0, cursor="crosshair")
        self._vbar = ttk.Scrollbar(canvas_wrap, orient="vertical", command=self.canvas.yview)
        self._hbar = ttk.Scrollbar(canvas_wrap, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(xscrollcommand=self._hbar.set, yscrollcommand=self._vbar.set)

        self.canvas.grid(row=0, column=0, sticky="nsew")
        self._vbar.grid(row=0, column=1, sticky="ns")
        self._hbar.grid(row=1, column=0, sticky="ew")

        self.canvas.bind("<Configure>", lambda _e: self.render())
        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        self.canvas.bind("<Button-3>", self._on_right_click)
        self.canvas.bind("<ButtonPress-2>", lambda e: self.canvas.scan_mark(e.x, e.y))
        self.canvas.bind("<B2-Motion>", lambda e: self.canvas.scan_dragto(e.x, e.y, gain=1))
        self.canvas.bind("<MouseWheel>", self._on_mouse_wheel)
        self.canvas.bind("<Button-4>", lambda e: self._on_mouse_wheel_linux(e, 1))
        self.canvas.bind("<Button-5>", lambda e: self._on_mouse_wheel_linux(e, -1))
        self.bind("<Destroy>", self._on_pane_destroy)

    def _build_toolbar(self, compact: bool) -> None:
        bar = tk.Frame(self, bg="#F1F5F9", padx=6, pady=5)
        bar.pack(fill="x")

        row1 = tk.Frame(bar, bg="#F1F5F9")
        row1.pack(fill="x", pady=(0, 4))
        row2 = tk.Frame(bar, bg="#F1F5F9")
        row2.pack(fill="x")

        for label, val in ANNOTATION_TOOLS:
            tk.Radiobutton(
                row1,
                text=label,
                variable=self.current_tool,
                value=val,
                indicatoron=False,
                bg="#FFFFFF",
                selectcolor="#FEE2E2",
                fg="#0F172A",
                font=(UI_FONT, 8 if compact else 9, "bold"),
                padx=5 if compact else 6,
                pady=3,
                relief="groove",
                cursor="hand2",
            ).pack(side="left", padx=1)

        for idx, (_cname, chex) in enumerate(COLOR_SWATCHES):
            tk.Radiobutton(
                row2,
                text="",
                variable=self.current_color,
                value=chex,
                indicatoron=False,
                bg=chex,
                selectcolor=chex,
                width=2,
                relief="raised",
                cursor="hand2",
            ).pack(side="left", padx=(0 if idx == 0 else 2, 0))

        tk.Checkbutton(
            row2,
            text="Glow",
            variable=self.glow_var,
            bg="#F1F5F9",
            fg="#0F172A",
            font=(UI_FONT, 8, "bold"),
            cursor="hand2",
        ).pack(side="left", padx=(6, 2))

        tk.Checkbutton(
            row2,
            text="Auto-Convert",
            variable=self.smart_pen_var,
            bg="#F1F5F9",
            fg="#0F172A",
            font=(UI_FONT, 8, "bold"),
            cursor="hand2",
        ).pack(side="left", padx=2)

        shape_combo = ttk.Combobox(
            row2,
            textvariable=self.current_shape,
            values=[lbl for lbl, _k in SHAPE_OPTIONS],
            state="readonly",
            width=11,
        )
        shape_combo.pack(side="left", padx=3)
        shape_combo.bind("<<ComboboxSelected>>", lambda _e: self.current_tool.set("shape"))

        width_combo = ttk.Combobox(
            row2,
            textvariable=self.stroke_width_var,
            values=["3px", "5px", "8px"],
            state="readonly",
            width=4,
        )
        width_combo.pack(side="left", padx=2)

        ttk.Button(row2, text="Undo", width=5, command=self.undo_annotation).pack(side="right", padx=2)
        ttk.Button(row2, text="Reset Crop", command=self.reset_crop).pack(side="right", padx=2)
        ttk.Button(row2, text="Zoom +", width=6, command=self.zoom_in).pack(side="right", padx=1)
        ttk.Button(row2, textvariable=self._zoom_btn_var, width=8, command=self.reset_zoom).pack(side="right", padx=1)
        ttk.Button(row2, text="Zoom -", width=6, command=self.zoom_out).pack(side="right", padx=1)
        self.auto_mark_btn = tk.Button(
            row2,
            text="Auto-Mark",
            bg="#4F46E5",
            fg="#FFFFFF",
            activebackground="#4338CA",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            relief="flat",
            padx=8,
            pady=2,
            cursor="hand2",
            command=self.run_auto_mark,
        )
        self.auto_mark_btn.pack(side="right", padx=(2, 6))

    def _on_pane_destroy(self, _event=None) -> None:
        self._cancel_smart_timer()
        if self._auto_mark_poll_id is not None:
            try:
                self.after_cancel(self._auto_mark_poll_id)
            except tk.TclError:
                pass
            self._auto_mark_poll_id = None

    def _cancel_smart_timer(self) -> None:
        if self._smart_after_id is not None:
            try:
                self.after_cancel(self._smart_after_id)
            except tk.TclError:
                pass
            self._smart_after_id = None

    def _get_stroke_width(self) -> int:
        raw = str(self.stroke_width_var.get() or "5px").replace("px", "").strip()
        try:
            return max(2, min(14, int(raw)))
        except ValueError:
            return 5

    def _get_selected_shape_key(self) -> str:
        sel = self.current_shape.get()
        for lbl, key in SHAPE_OPTIONS:
            if lbl == sel:
                return key
        return "rounded_box"

    def clear(self) -> None:
        self._cancel_smart_timer()
        self._pending_strokes.clear()
        self._tk_photo = None
        self._zoom_factor = 1.0
        self._focus_nx = 0.5
        self._focus_ny = 0.5
        self._pending_anchor = None
        self._zoom_btn_var.set("Fit")
        self.canvas.delete("all")
        self.canvas.configure(scrollregion=(0, 0, 1, 1))

    def _update_zoom_label(self) -> None:
        pct = int(round(self._canvas_scale * 100))
        if abs(self._zoom_factor - 1.0) < 0.01:
            self._zoom_btn_var.set(f"Fit ({pct}%)")
        else:
            self._zoom_btn_var.set(f"{pct}%")

    def _zoom_by(
        self,
        factor_mult: float,
        view_x: Optional[float] = None,
        view_y: Optional[float] = None,
    ) -> None:
        step = self._step_getter()
        if not step:
            return
        new_factor = max(0.25, min(6.0, self._zoom_factor * factor_mult))
        if abs(new_factor - self._zoom_factor) < 1e-4:
            return
        actual_w = max(1, self.canvas.winfo_width())
        actual_h = max(1, self.canvas.winfo_height())
        disp_w, disp_h = self._disp_size

        if view_x is not None and view_y is not None and disp_w > 1 and disp_h > 1:
            cx = self.canvas.canvasx(view_x)
            cy = self.canvas.canvasy(view_y)
            nx = max(0.0, min(1.0, cx / disp_w))
            ny = max(0.0, min(1.0, cy / disp_h))
            self._focus_nx, self._focus_ny = nx, ny
            vx, vy = float(view_x), float(view_y)
        else:
            nx, ny = self._focus_nx, self._focus_ny
            vx, vy = actual_w / 2.0, actual_h / 2.0

        self._zoom_factor = new_factor
        self._pending_anchor = (nx, ny, vx, vy)
        self.render()

    def zoom_in(self) -> None:
        self._zoom_by(1.25)

    def zoom_out(self) -> None:
        self._zoom_by(1.0 / 1.25)

    def reset_zoom(self, render: bool = True) -> None:
        self._zoom_factor = 1.0
        self._focus_nx = 0.5
        self._focus_ny = 0.5
        self._pending_anchor = None
        if render:
            self.render()

    def _on_mouse_wheel(self, event) -> None:
        delta = getattr(event, "delta", 0)
        if delta > 0:
            self._zoom_by(1.2, event.x, event.y)
        elif delta < 0:
            self._zoom_by(1.0 / 1.2, event.x, event.y)

    def _on_mouse_wheel_linux(self, event, direction: int) -> None:
        if direction > 0:
            self._zoom_by(1.2, event.x, event.y)
        else:
            self._zoom_by(1.0 / 1.2, event.x, event.y)

    def _on_right_click(self, event) -> None:
        if self._step_getter() is None:
            return
        if self.current_tool.get() == "zoom":
            self._zoom_by(1.0 / 1.35, event.x, event.y)

    def render(self) -> None:
        self.canvas.delete("all")
        step = self._step_getter()
        if not step:
            self._disp_size = (1, 1)
            self.canvas.configure(scrollregion=(0, 0, 1, 1))
            return
        raw_path = step.get("raw_path", "")
        if not raw_path or not os.path.exists(raw_path):
            self._disp_size = (1, 1)
            self.canvas.configure(scrollregion=(0, 0, 1, 1))
            return

        crop = step.get("crop")
        if crop and len(crop) == 4:
            self._crop_ox = min(int(crop[0]), int(crop[2]))
            self._crop_oy = min(int(crop[1]), int(crop[3]))
        else:
            self._crop_ox, self._crop_oy = 0, 0

        try:
            rendered = render_annotated_image(raw_path, step.get("annotations", []), crop=crop)
            actual_w = self.canvas.winfo_width()
            actual_h = self.canvas.winfo_height()
            cw = max(120, actual_w - 16)
            ch = max(120, actual_h - 16)
            fit_scale = min(cw / max(1, rendered.width), ch / max(1, rendered.height))
            scale = max(0.1, fit_scale * self._zoom_factor)
            self._canvas_scale = scale
            disp_w = max(1, int(round(rendered.width * scale)))
            disp_h = max(1, int(round(rendered.height * scale)))
            self._disp_size = (disp_w, disp_h)

            disp_img = rendered.resize((disp_w, disp_h), Image.Resampling.LANCZOS)
            self._tk_photo = ImageTk.PhotoImage(disp_img, master=self.canvas)
            self.canvas.create_image(0, 0, anchor="nw", image=self._tk_photo)
            self.canvas.configure(scrollregion=(0, 0, disp_w, disp_h))
            self._update_zoom_label()

            anchor = self._pending_anchor
            self._pending_anchor = None
            if anchor is not None and actual_w > 16 and actual_h > 16:
                nx, ny, vx, vy = anchor
                if disp_w > actual_w:
                    x_left = max(0.0, min(float(disp_w - actual_w), nx * disp_w - vx))
                    self.canvas.xview_moveto(x_left / disp_w)
                else:
                    self.canvas.xview_moveto(0.0)
                if disp_h > actual_h:
                    y_top = max(0.0, min(float(disp_h - actual_h), ny * disp_h - vy))
                    self.canvas.yview_moveto(y_top / disp_h)
                else:
                    self.canvas.yview_moveto(0.0)
            elif self._zoom_factor <= 1.01:
                self.canvas.xview_moveto(0.0)
                self.canvas.yview_moveto(0.0)

            if actual_w <= 16 or actual_h <= 16:
                self.after(60, self.render)
        except Exception as exc:
            self._tk_photo = None
            self._disp_size = (1, 1)
            self.canvas.configure(scrollregion=(0, 0, 1, 1))
            self.canvas.create_text(
                20,
                20,
                anchor="nw",
                fill="#FCA5A5",
                font=(UI_FONT, 10, "bold"),
                text=f"Could not render screenshot preview:\n{exc}",
            )

    def _canvas_to_raw(self, cx: float, cy: float) -> tuple[int, int]:
        rx = int(cx / self._canvas_scale) + self._crop_ox
        ry = int(cy / self._canvas_scale) + self._crop_oy
        return rx, ry

    def _update_focus_from_canvas_xy(self, cx: float, cy: float) -> None:
        disp_w, disp_h = self._disp_size
        if disp_w > 1 and disp_h > 1:
            self._focus_nx = max(0.0, min(1.0, cx / disp_w))
            self._focus_ny = max(0.0, min(1.0, cy / disp_h))

    def _clear_drag_previews(self) -> None:
        if self._drag_preview_id is not None:
            self.canvas.delete(self._drag_preview_id)
            self._drag_preview_id = None
        for item_id in self._stylus_preview_ids:
            self.canvas.delete(item_id)
        self._stylus_preview_ids.clear()
        self._stylus_canvas_pts.clear()

    def _on_press(self, event) -> None:
        if self._step_getter() is None:
            return
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        self._update_focus_from_canvas_xy(cx, cy)
        tool = self.current_tool.get()
        if tool == "zoom":
            shift_held = bool(getattr(event, "state", 0) & 0x0001)
            self._zoom_by(1.0 / 1.35 if shift_held else 1.35, event.x, event.y)
            self._drag_start = None
            return
        self._drag_start = (cx, cy)
        if tool == "stylus":
            self._stylus_canvas_pts = [(cx, cy)]
            self._stylus_preview_ids = []

    def _on_drag(self, event) -> None:
        if self._drag_start is None:
            return
        tool = self.current_tool.get()
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        color = self.current_color.get() if tool != "blur" else "#64748B"

        if tool == "stylus":
            if self._stylus_canvas_pts:
                lx, ly = self._stylus_canvas_pts[-1]
                if math.hypot(cx - lx, cy - ly) >= 2.0:
                    w = max(2, int(round(self._get_stroke_width() * min(1.5, max(0.7, self._canvas_scale)))))
                    seg_id = self.canvas.create_line(
                        lx, ly, cx, cy, fill=color, width=w, capstyle=tk.ROUND, smooth=True
                    )
                    self._stylus_preview_ids.append(seg_id)
                    self._stylus_canvas_pts.append((cx, cy))
            return

        if self._drag_preview_id is not None:
            self.canvas.delete(self._drag_preview_id)
            self._drag_preview_id = None

        x0, y0 = self._drag_start
        if tool in ("numbered_box", "box", "blur", "crop", "shape"):
            dash = (4, 4) if tool == "crop" else None
            self._drag_preview_id = self.canvas.create_rectangle(
                x0,
                y0,
                cx,
                cy,
                outline="#FFFFFF" if tool == "crop" else color,
                width=3,
                dash=dash,
            )
        elif tool == "circle":
            self._drag_preview_id = self.canvas.create_oval(
                x0, y0, cx, cy, outline=color, width=3
            )
        elif tool == "arrow":
            self._drag_preview_id = self.canvas.create_line(
                x0, y0, cx, cy, fill=color, width=3, arrow=tk.LAST
            )

    def _on_release(self, event) -> None:
        step = self._step_getter()
        if self._drag_start is None or step is None:
            return

        tool = self.current_tool.get()
        x0, y0 = self._drag_start
        self._drag_start = None
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        self._update_focus_from_canvas_xy(cx, cy)

        if tool == "stylus":
            raw_canvas_pts = list(self._stylus_canvas_pts)
            if not raw_canvas_pts or math.hypot(cx - raw_canvas_pts[-1][0], cy - raw_canvas_pts[-1][1]) >= 1.5:
                raw_canvas_pts.append((cx, cy))
            self._clear_drag_previews()
            raw_pts = [self._canvas_to_raw(px, py) for px, py in raw_canvas_pts]
            self.apply_stylus_stroke(raw_pts)
            return

        self._clear_drag_previews()
        rx1, ry1 = self._canvas_to_raw(x0, y0)
        rx2, ry2 = self._canvas_to_raw(cx, cy)
        self.apply_tool_gesture(rx1, ry1, rx2, ry2)

    def apply_stylus_stroke(
        self,
        raw_pts: list[tuple[int, int]],
        flush_now: bool = False,
    ) -> None:
        """Add a Hello-style stylus stroke and auto-detect shapes, symbols, or handwritten text."""
        step = self._step_getter()
        if step is None or len(raw_pts) < 2:
            return
        color = self.current_color.get()
        width = self._get_stroke_width()
        glow = bool(self.glow_var.get())
        anns = step.setdefault("annotations", [])

        self._smart_seq += 1
        token = self._smart_seq
        stroke_ann = {
            "type": "stylus",
            "points": [[int(p[0]), int(p[1])] for p in raw_pts],
            "color": color,
            "width": width,
            "glow": glow,
            "_smart_id": token,
        }
        anns.append(stroke_ann)

        if not self.smart_pen_var.get():
            self._cancel_smart_timer()
            self._pending_strokes.clear()
            self.render()
            if self._on_change:
                self._on_change()
            return

        # Fast path for clear single-stroke geometric shapes & arrows when not mid-word
        if not self._pending_strokes:
            single = recognize_single_stroke(raw_pts, color=color, width=width, glow=glow)
            if single is not None:
                is_large_circle = single.get("type") == "circle" and max(
                    abs(single["x2"] - single["x1"]), abs(single["y2"] - single["y1"])
                ) >= 48
                if single.get("type") != "circle" or is_large_circle:
                    anns[-1] = single
                    self.render()
                    if self._on_change:
                        self._on_change()
                    return

        # Buffer strokes for 750ms so multi-stroke letters/words or 'X' crosses are captured together
        self._pending_strokes.append({"token": token, "points": raw_pts, "color": color, "width": width, "glow": glow})
        self.render()
        if self._on_change:
            self._on_change()

        self._cancel_smart_timer()
        if flush_now:
            self._flush_smart_strokes()
        else:
            self._smart_after_id = self.after(750, self._flush_smart_strokes)

    def _flush_smart_strokes(self) -> None:
        self._smart_after_id = None
        if not self._pending_strokes:
            return
        batch = list(self._pending_strokes)
        self._pending_strokes.clear()

        step = self._step_getter()
        if step is None:
            return
        anns = step.get("annotations") or []
        tokens = {item["token"] for item in batch}
        matching_indices = [i for i, a in enumerate(anns) if a.get("_smart_id") in tokens]
        if not matching_indices:
            return

        last = batch[-1]
        pts_list = [item["points"] for item in batch]
        converted = recognize_stroke_group(
            pts_list,
            color=last["color"],
            width=last["width"],
            glow=last["glow"],
        )
        if converted is None:
            # Keep silky Hello-style stylus ink as-is and strip internal _smart_id marker
            for idx in matching_indices:
                anns[idx].pop("_smart_id", None)
            return

        insert_at = matching_indices[0]
        for idx in reversed(matching_indices):
            anns.pop(idx)
        anns.insert(insert_at, converted)
        self.render()
        if self._on_change:
            self._on_change()

    def run_auto_mark(self) -> None:
        """Auto-detect UI controls on the current step screenshot and place glowing marks."""
        step = self._step_getter()
        if not step:
            return
        raw_path = step.get("raw_path", "")
        if not raw_path or not os.path.exists(raw_path):
            return

        self.auto_mark_btn.config(state="disabled", text="Scanning...")
        color = self.current_color.get()
        glow = bool(self.glow_var.get())
        existing = list(step.get("annotations") or [])
        crop = step.get("crop")

        def _worker() -> None:
            try:
                marks = auto_detect_and_mark(
                    raw_path,
                    existing_annotations=existing,
                    crop=crop,
                    color=color,
                    max_marks=5,
                    glow=glow,
                )
                self._auto_mark_queue.put((step, marks, None))
            except Exception as exc:
                self._auto_mark_queue.put((step, [], str(exc)))

        threading.Thread(target=_worker, daemon=True).start()
        if self._auto_mark_poll_id is None:
            self._auto_mark_poll_id = self.after(60, self._poll_auto_mark)

    def _poll_auto_mark(self) -> None:
        self._auto_mark_poll_id = None
        try:
            step, marks, err = self._auto_mark_queue.get_nowait()
        except queue.Empty:
            self._auto_mark_poll_id = self.after(60, self._poll_auto_mark)
            return

        try:
            self.auto_mark_btn.config(state="normal", text="Auto-Mark")
        except tk.TclError:
            return

        if err:
            messagebox.showwarning("Auto-Mark", f"Could not auto-detect controls:\n{err}", parent=self._dialog_parent)
            return
        if marks and self._step_getter() is step:
            step.setdefault("annotations", []).extend(marks)
            self.render()
            if self._on_change:
                self._on_change()
        elif not marks:
            messagebox.showinfo("Auto-Mark", "No additional UI controls detected on this screenshot.", parent=self._dialog_parent)

    def apply_tool_gesture(self, rx1: int, ry1: int, rx2: int, ry2: int, callout_text: Optional[str] = None) -> None:
        """Apply the currently active annotation tool in raw image coordinates."""
        step = self._step_getter()
        if step is None:
            return
        tool = self.current_tool.get()
        color = self.current_color.get()
        width = self._get_stroke_width()
        glow = bool(self.glow_var.get())
        anns = step.setdefault("annotations", [])

        if tool == "numbered_box" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            next_num = sum(1 for a in anns if a.get("label")) + 1
            anns.append(
                {"type": "box", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2, "color": color, "width": width, "glow": glow, "label": str(next_num)}
            )
        elif tool == "box" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append({"type": "box", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2, "color": color, "width": width, "glow": glow})
        elif tool == "circle" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append({"type": "circle", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2, "color": color, "width": width, "glow": glow})
        elif tool == "shape" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append(
                {
                    "type": "shape",
                    "shape": self._get_selected_shape_key(),
                    "x1": rx1,
                    "y1": ry1,
                    "x2": rx2,
                    "y2": ry2,
                    "color": color,
                    "width": width,
                    "glow": glow,
                }
            )
        elif tool == "arrow" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append({"type": "arrow", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2, "color": color, "width": width, "glow": glow})
        elif tool == "cursor":
            dist = math.hypot(rx2 - rx1, ry2 - ry1)
            scale = max(0.85, min(2.2, dist / 28.0)) if dist > 12 else 1.15
            anns.append({"type": "cursor", "x": rx1, "y": ry1, "color": color, "scale": round(scale, 2), "glow": glow})
        elif tool == "hand":
            dist = math.hypot(rx2 - rx1, ry2 - ry1)
            scale = max(0.85, min(2.2, dist / 28.0)) if dist > 12 else 1.15
            anns.append({"type": "hand", "x": rx1, "y": ry1, "color": color, "scale": round(scale, 2), "glow": glow})
        elif tool == "blur" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append({"type": "blur", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2})
        elif tool == "crop" and abs(rx2 - rx1) > 25 and abs(ry2 - ry1) > 25:
            step["crop"] = [rx1, ry1, rx2, ry2]
            self._zoom_factor = 1.0
            self._focus_nx = 0.5
            self._focus_ny = 0.5
            self._pending_anchor = None
        elif tool == "badge":
            next_num = sum(1 for a in anns if a.get("label")) + 1
            anns.append({"type": "badge", "x": rx2, "y": ry2, "label": str(next_num), "color": color})
        elif tool == "callout":
            text = callout_text
            if text is None:
                was_topmost = False
                try:
                    was_topmost = bool(self._dialog_parent.attributes("-topmost"))
                    if was_topmost:
                        self._dialog_parent.attributes("-topmost", False)
                except tk.TclError:
                    was_topmost = False
                try:
                    text = simpledialog.askstring("Callout Text", "Enter callout label:", parent=self._dialog_parent)
                finally:
                    if was_topmost:
                        try:
                            self._dialog_parent.attributes("-topmost", True)
                            self._dialog_parent.lift()
                        except tk.TclError:
                            pass
            if text and text.strip():
                anns.append({"type": "callout", "x": rx2, "y": ry2, "text": text.strip(), "color": color, "glow": glow, "style": "hello"})
        elif tool == "click":
            anns.append({"type": "click", "x": rx2, "y": ry2, "label": str(self._step_number_getter()), "color": color, "glow": glow})

        self.render()
        if self._on_change:
            self._on_change()

    def undo_annotation(self) -> None:
        self._cancel_smart_timer()
        self._pending_strokes.clear()
        step = self._step_getter()
        if not step:
            return
        anns = step.get("annotations", [])
        if anns:
            anns.pop()
            self.render()
            if self._on_change:
                self._on_change()

    def reset_crop(self) -> None:
        step = self._step_getter()
        if not step:
            return
        step["crop"] = None
        self._zoom_factor = 1.0
        self._focus_nx = 0.5
        self._focus_ny = 0.5
        self._pending_anchor = None
        self.render()
        if self._on_change:
            self._on_change()


class QuickAnnotateDialog(tk.Toplevel):
    """Immediate 'Capture & Annotate Right Now' popup shown right after capturing a step."""

    def __init__(
        self,
        parent: tk.Misc,
        step: dict,
        step_number: int,
        on_keep: Callable[[dict], None],
        on_discard: Callable[[dict], None],
        icon_photo: Optional[ImageTk.PhotoImage] = None,
        project_meta: Optional[dict] = None,
    ) -> None:
        super().__init__(parent)
        self.step = step
        self.step_number = step_number
        self._on_keep = on_keep
        self._on_discard = on_discard
        self._project_meta = dict(project_meta or {})
        self._resolved = False

        self.title(f"{APP_NAME} — Annotate Step {step_number}")
        self.geometry("1160x760")
        self.minsize(980, 620)
        self.configure(bg="#F8FAFC")
        _apply_window_icon(self, icon_photo)

        # Center on screen using parent metrics before building widgets to avoid
        # calling update_idletasks() on an unpopulated X11 Toplevel.
        try:
            sw, sh = parent.winfo_screenwidth(), parent.winfo_screenheight()
        except tk.TclError:
            sw, sh = 1280, 800
        px = max(20, (sw - 1160) // 2)
        py = max(20, (sh - 760) // 2)
        self.geometry(f"1160x760+{px}+{py}")

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self.discard)
        self.bind("<Escape>", lambda _e: self.discard())

        try:
            self.attributes("-topmost", True)
        except tk.TclError:
            pass
        self.lift()
        self.after(30, self._activate_dialog)
        self.after(70, self.canvas_pane.render)

    def _activate_dialog(self) -> None:
        if self._resolved:
            return
        try:
            if not self.winfo_exists():
                return
            self.lift()
            self.focus_force()
            self.grab_set()
        except tk.TclError:
            pass

    def _build_ui(self) -> None:
        # Header banner
        hdr = tk.Frame(self, bg="#1E293B", padx=12, pady=8)
        hdr.pack(fill="x")
        tk.Label(
            hdr,
            text=f"Step {self.step_number} Captured — Annotate & Describe",
            bg="#1E293B",
            fg="#FFFFFF",
            font=(UI_FONT, 11, "bold"),
        ).pack(side="left")
        tk.Label(
            hdr,
            text="Recording paused while annotating",
            bg="#1E293B",
            fg="#94A3B8",
            font=(UI_FONT, 9),
        ).pack(side="right")

        # Body split: left interactive canvas, right text fields
        body = tk.PanedWindow(self, orient="horizontal", sashwidth=5, bg="#CBD5E1")
        body.pack(fill="both", expand=True)

        self.canvas_pane = AnnotatedCanvasPane(
            body,
            step_getter=lambda: self.step,
            step_number_getter=lambda: self.step_number,
            dialog_parent=self,
            compact=True,
        )
        body.add(self.canvas_pane, minsize=560)

        right = tk.Frame(body, bg="#F8FAFC", padx=12, pady=12, width=330)
        body.add(right, minsize=290)

        tk.Label(right, text="Step Title:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.title_var = tk.StringVar(value=self.step.get("title", ""))
        self.title_entry = ttk.Entry(right, textvariable=self.title_var)
        self.title_entry.pack(fill="x", pady=(2, 10))

        nav_hdr = tk.Frame(right, bg="#F8FAFC")
        nav_hdr.pack(fill="x")
        tk.Label(nav_hdr, text="Navigation Path:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(side="left")
        ttk.Button(nav_hdr, text="Insert ➡", width=9, command=self._insert_arrow).pack(side="right")

        self.nav_var = tk.StringVar(value=self.step.get("menu_path", ""))
        self.nav_entry = ttk.Entry(right, textvariable=self.nav_var)
        self.nav_entry.pack(fill="x", pady=(2, 10))

        tk.Label(right, text="Description:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.desc_text = scrolledtext.ScrolledText(right, height=7, font=(UI_FONT, 10), wrap="word")
        self.desc_text.insert("1.0", self.step.get("description", ""))
        self.desc_text.pack(fill="x", pady=(2, 10))

        tk.Label(right, text="Optional Note / Tip:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.note_text = scrolledtext.ScrolledText(right, height=3, font=(UI_FONT, 10), wrap="word")
        self.note_text.insert("1.0", self.step.get("note", ""))
        self.note_text.pack(fill="x", pady=(2, 10))

        tk.Label(
            right,
            text="Draw boxes, arrows, badges, callouts, blur, or crop directly on the screenshot.",
            bg="#F1F5F9",
            fg="#334155",
            font=(UI_FONT, 8),
            justify="left",
            wraplength=280,
            padx=8,
            pady=6,
        ).pack(fill="x", pady=(4, 0))

        # Footer action bar
        footer = tk.Frame(self, bg="#E2E8F0", padx=12, pady=10)
        footer.pack(fill="x", side="bottom")

        tk.Button(
            footer,
            text="✕ Discard",
            bg="#DC2626",
            fg="#FFFFFF",
            activebackground="#B91C1C",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.discard,
        ).pack(side="left")

        tk.Button(
            footer,
            text="💾 Save Step As (PDF / Word / Image)...",
            bg="#334155",
            fg="#FFFFFF",
            activebackground="#1E293B",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.save_step_as,
        ).pack(side="left", padx=10)

        tk.Button(
            footer,
            text="✓ Keep & Continue",
            bg="#16A34A",
            fg="#FFFFFF",
            activebackground="#15803D",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 10, "bold"),
            relief="flat",
            padx=18,
            pady=6,
            cursor="hand2",
            command=self.keep,
        ).pack(side="right")

    def _insert_arrow(self) -> None:
        cur = self.nav_var.get()
        sep = " ➡ " if cur and not cur.endswith(" ") else "➡ "
        self.nav_var.set(cur + sep)
        self.nav_entry.focus_set()
        self.nav_entry.icursor(tk.END)

    def _sync_fields_to_step(self) -> None:
        self.step["title"] = self.title_var.get().strip() or f"Step {self.step_number}"
        self.step["menu_path"] = self.nav_var.get().strip()
        self.step["description"] = self.desc_text.get("1.0", "end-1c").strip()
        self.step["note"] = self.note_text.get("1.0", "end-1c").strip()

    def save_step_as(self, out_path: Optional[str] = None) -> Optional[str]:
        self._sync_fields_to_step()
        try:
            if out_path is not None:
                return _export_single_step_to_path(self.step, self.step_number, out_path, project_meta=self._project_meta)
            try:
                self.attributes("-topmost", False)
            except tk.TclError:
                pass
            try:
                saved = _save_step_as_dialog(self.step, self.step_number, parent=self, project_meta=self._project_meta)
                if saved:
                    verified = _verify_saved_files([saved])[0]
                    messagebox.showinfo("Step Saved", f"Saved step to:\n\n{verified}", parent=self)
                    return verified
                return None
            finally:
                if not self._resolved:
                    try:
                        self.attributes("-topmost", True)
                        self.lift()
                    except tk.TclError:
                        pass
        except Exception as exc:
            messagebox.showerror("Save Step Error", f"Failed to save step:\n{exc}", parent=self)
            return None

    def save_image_as(self) -> Optional[str]:
        return self.save_step_as()

    def keep(self) -> None:
        if self._resolved:
            return
        self.canvas_pane._cancel_smart_timer()
        if self.canvas_pane._pending_strokes:
            self.canvas_pane._flush_smart_strokes()
        self._resolved = True
        self._sync_fields_to_step()
        try:
            self.grab_release()
        except tk.TclError:
            pass
        self.destroy()
        self._on_keep(self.step)

    def discard(self) -> None:
        if self._resolved:
            return
        self._resolved = True
        try:
            self.grab_release()
        except tk.TclError:
            pass
        self.destroy()
        self._on_discard(self.step)


class AnimatedBlockIndicator(tk.Canvas):
    """Compact 4-block animated pulse indicator for recording and background video/export tasks."""

    _PALETTES = {
        "idle": ("#334155", "#334155", "#334155", "#334155"),
        "paused": ("#F59E0B", "#92400E", "#F59E0B", "#92400E"),
        "recording": ("#EF4444", "#F87171", "#FCA5A5", "#991B1B"),
        "busy": ("#3B82F6", "#60A5FA", "#38BDF8", "#1D4ED8"),
    }

    def __init__(self, parent: tk.Misc, bg: str = "#0F172A", block_size: int = 8, gap: int = 4) -> None:
        width = block_size * 4 + gap * 5
        height = block_size + 10
        super().__init__(parent, width=width, height=height, bg=bg, highlightthickness=0, bd=0)
        self._bg = bg
        self._block_size = block_size
        self._gap = gap
        self._mode = "idle"
        self._phase = 0
        self._after_id: Optional[str] = None
        self._rects: list[int] = []

        for i in range(4):
            x1 = gap + i * (block_size + gap)
            y1 = 5
            rid = self.create_rectangle(
                x1, y1, x1 + block_size, y1 + block_size,
                fill="#334155", outline="",
            )
            self._rects.append(rid)

        self.bind("<Destroy>", self._on_destroy)

    def start(self, mode: str = "recording") -> None:
        self._mode = mode if mode in self._PALETTES else "busy"
        if self._after_id is None:
            self._tick()

    def set_paused(self, paused: bool) -> None:
        if paused:
            self.start("paused")
        else:
            self.start("recording")

    def stop(self) -> None:
        self._mode = "idle"
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None
        self._draw_frame(idle=True)

    def _draw_frame(self, idle: bool = False) -> None:
        colors = self._PALETTES["idle"] if idle else self._PALETTES.get(self._mode, self._PALETTES["busy"])
        bs = self._block_size
        gap = self._gap
        for i, rid in enumerate(self._rects):
            x1 = gap + i * (bs + gap)
            if idle:
                y_off = 0
                c = colors[0]
            else:
                step = (i - self._phase) % 4
                y_off = -3 if step == 0 else (-1 if step == 1 else 0)
                c = colors[step]
            try:
                self.coords(rid, x1, 5 + y_off, x1 + bs, 5 + bs + y_off)
                self.itemconfig(rid, fill=c)
            except tk.TclError:
                return

    def _tick(self) -> None:
        if self._mode == "idle":
            self._after_id = None
            return
        self._draw_frame(idle=False)
        self._phase = (self._phase + 1) % 4
        try:
            self._after_id = self.after(150, self._tick)
        except tk.TclError:
            self._after_id = None

    def _on_destroy(self, _event=None) -> None:
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None


class VideoEditorDialog(tk.Toplevel):
    """Screen-Studio-style Video Speed, Smooth Zoom, and Annotation Editor."""

    SPEED_OPTIONS = (0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5)
    ZOOM_OPTIONS = (1.0, 1.25, 1.5, 2.0, 2.5)

    def __init__(
        self,
        parent: tk.Misc,
        project: dict,
        video_meta: Optional[dict],
        segments: Optional[list[dict]] = None,
        on_segments_changed: Optional[Callable[[list[dict]], None]] = None,
        icon_photo: Optional[ImageTk.PhotoImage] = None,
    ) -> None:
        super().__init__(parent)
        self.project = project
        self.video_meta = video_meta
        self._on_segments_changed = on_segments_changed
        self.segments: list[dict] = (
            [dict(s) for s in segments] if segments else build_default_segments(project, video_meta)
        )
        self.selected_seg_idx: Optional[int] = 0 if self.segments else None
        self._preview_photo: Optional[ImageTk.PhotoImage] = None
        self._preview_box: tuple[int, int, int, int] = (0, 0, 1, 1)
        self._exporting = False
        self._closed = False
        self._suppress_sync = False
        self._ui_queue: queue.SimpleQueue = queue.SimpleQueue()
        self._ui_drain_after_id: Optional[str] = None

        self.title(f"{APP_NAME} — Video Speed & Zoom Editor")
        self.geometry("1160x740")
        self.minsize(940, 620)
        self.configure(bg="#F8FAFC")
        _apply_window_icon(self, icon_photo)

        self.speed_var = tk.DoubleVar(value=1.0)
        self.zoom_var = tk.DoubleVar(value=1.0)
        self.show_anns_var = tk.BooleanVar(value=True)
        self.show_banner_var = tk.BooleanVar(value=True)
        self.seg_info_var = tk.StringVar(value="")
        self.focus_info_var = tk.StringVar(value="Focus: Center (0.50, 0.50)")
        self.total_dur_var = tk.StringVar(value="")
        self.export_status_var = tk.StringVar(value="Ready to export .mp4 or .gif")

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        if self.segments:
            self._refresh_segment_list()
            self._select_segment(0)
        self._ui_drain_after_id = self.after(30, self._drain_ui_queue)
        self.after(60, self._render_preview)

    def _build_ui(self) -> None:
        hdr = tk.Frame(self, bg="#1E293B", padx=14, pady=9)
        hdr.pack(fill="x")
        tk.Label(
            hdr,
            text="🎬 Video Speed, Smooth Zoom & Annotation Editor",
            bg="#1E293B",
            fg="#FFFFFF",
            font=(UI_FONT, 11, "bold"),
        ).pack(side="left")
        tk.Label(
            hdr,
            textvariable=self.total_dur_var,
            bg="#1E293B",
            fg="#94A3B8",
            font=(UI_FONT, 9, "bold"),
        ).pack(side="right")

        body = tk.PanedWindow(self, orient="horizontal", sashwidth=5, bg="#CBD5E1")
        body.pack(fill="both", expand=True)

        # Left: Timeline Segments
        left = tk.Frame(body, bg="#F8FAFC", width=265)
        body.add(left, minsize=220)
        tk.Label(
            left,
            text="Timeline Segments",
            bg="#F8FAFC",
            fg="#0F172A",
            font=(UI_FONT, 10, "bold"),
            anchor="w",
            padx=10,
            pady=8,
        ).pack(fill="x")

        wrap = tk.Frame(left, bg="#F8FAFC", padx=8, pady=4)
        wrap.pack(fill="both", expand=True)
        self.seg_listbox = tk.Listbox(
            wrap,
            font=(UI_FONT, 9),
            activestyle="none",
            selectbackground="#2563EB",
            selectforeground="#FFFFFF",
            relief="solid",
            bd=1,
        )
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.seg_listbox.yview)
        self.seg_listbox.config(yscrollcommand=sb.set)
        self.seg_listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.seg_listbox.bind("<<ListboxSelect>>", self._on_segment_selected)

        # Center: Live Zoom & Annotation Preview
        center = tk.Frame(body, bg="#1E293B")
        body.add(center, minsize=480)
        tk.Label(
            center,
            text="Live Preview — Click anywhere on frame to set zoom-in target",
            bg="#0F172A",
            fg="#CBD5E1",
            font=(UI_FONT, 9),
            pady=5,
        ).pack(fill="x")

        self.preview_canvas = tk.Canvas(center, bg="#0F172A", highlightthickness=0, cursor="crosshair")
        self.preview_canvas.pack(fill="both", expand=True, padx=10, pady=10)
        self.preview_canvas.bind("<Configure>", lambda _e: self._render_preview())
        self.preview_canvas.bind("<Button-1>", self._on_preview_click)

        # Right: Speed, Zoom & Overlay Controls
        right = tk.Frame(body, bg="#F8FAFC", width=340, padx=12, pady=12)
        body.add(right, minsize=300)

        tk.Label(right, textvariable=self.seg_info_var, bg="#F1F5F9", fg="#0F172A", font=(UI_FONT, 9, "bold"), justify="left", anchor="w", padx=8, pady=8, wraplength=300).pack(fill="x", pady=(0, 10))

        # Speed buttons
        tk.Label(right, text="Playback Speed:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        spd_row = tk.Frame(right, bg="#F8FAFC")
        spd_row.pack(fill="x", pady=(4, 10))
        self._speed_buttons: dict[float, tk.Button] = {}
        for i, spd in enumerate(self.SPEED_OPTIONS):
            lbl = f"{spd:g}x"
            btn = tk.Button(
                spd_row,
                text=lbl,
                font=(UI_FONT, 8, "bold"),
                relief="groove",
                padx=6,
                pady=4,
                cursor="hand2",
                command=lambda v=spd: self.set_speed(v),
            )
            btn.grid(row=i // 4, column=i % 4, padx=2, pady=2, sticky="ew")
            spd_row.columnconfigure(i % 4, weight=1)
            self._speed_buttons[spd] = btn

        # Zoom controls
        zoom_hdr = tk.Frame(right, bg="#F8FAFC")
        zoom_hdr.pack(fill="x", pady=(4, 2))
        tk.Label(zoom_hdr, text="Smooth Zoom In / Out:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(side="left")
        ttk.Button(zoom_hdr, text="Zoom Out (1.0x)", command=lambda: self.set_zoom(1.0)).pack(side="right")

        zoom_btn_row = tk.Frame(right, bg="#F8FAFC")
        zoom_btn_row.pack(fill="x", pady=(2, 4))
        self._zoom_buttons: dict[float, tk.Button] = {}
        for i, z in enumerate(self.ZOOM_OPTIONS):
            btn = tk.Button(
                zoom_btn_row,
                text=f"{z:g}x",
                font=(UI_FONT, 8, "bold"),
                relief="groove",
                padx=5,
                pady=3,
                cursor="hand2",
                command=lambda v=z: self.set_zoom(v),
            )
            btn.grid(row=0, column=i, padx=2, sticky="ew")
            zoom_btn_row.columnconfigure(i, weight=1)
            self._zoom_buttons[z] = btn

        self.zoom_scale = tk.Scale(
            right,
            from_=1.0,
            to=2.5,
            resolution=0.05,
            orient="horizontal",
            variable=self.zoom_var,
            bg="#F8FAFC",
            highlightthickness=0,
            command=lambda _v: self._on_zoom_slider(),
        )
        self.zoom_scale.pack(fill="x", pady=(0, 4))

        focus_row = tk.Frame(right, bg="#F8FAFC")
        focus_row.pack(fill="x", pady=(0, 10))
        tk.Label(focus_row, textvariable=self.focus_info_var, bg="#F8FAFC", fg="#475569", font=(UI_FONT, 8)).pack(side="left")
        ttk.Button(focus_row, text="Center Focus", command=self._reset_focus).pack(side="right")

        # Overlays
        tk.Label(right, text="Step Overlays:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        tk.Checkbutton(
            right,
            text="Show Step Annotations",
            variable=self.show_anns_var,
            bg="#F8FAFC",
            command=self._sync_segment_toggles,
        ).pack(anchor="w", pady=2)
        tk.Checkbutton(
            right,
            text="Show Step Banner",
            variable=self.show_banner_var,
            bg="#F8FAFC",
            command=self._sync_segment_toggles,
        ).pack(anchor="w", pady=(0, 12))

        ttk.Button(right, text="Apply Speed & Zoom to All Segments", command=self.apply_to_all).pack(fill="x", pady=4)

        # Footer Export Bar
        footer = tk.Frame(self, bg="#0F172A", padx=12, pady=8)
        footer.pack(fill="x", side="bottom")

        self.video_block_anim = AnimatedBlockIndicator(footer, bg="#0F172A")
        self.video_block_anim.pack(side="left", padx=(0, 8))

        tk.Label(
            footer,
            textvariable=self.export_status_var,
            bg="#0F172A",
            fg="#E2E8F0",
            font=(UI_FONT, 9),
            anchor="w",
        ).pack(side="left", fill="x", expand=True)

        ttk.Button(footer, text="Close", command=self._on_close).pack(side="right", padx=6)
        self.export_btn = tk.Button(
            footer,
            text="🎬 Export Video (.mp4 / .gif)...",
            bg="#16A34A",
            fg="#FFFFFF",
            activebackground="#15803D",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
            command=self.export_video_dialog,
        )
        self.export_btn.pack(side="right", padx=4)

    def _current_segment(self) -> Optional[dict]:
        if self.selected_seg_idx is None or not (0 <= self.selected_seg_idx < len(self.segments)):
            return None
        return self.segments[self.selected_seg_idx]

    def _update_total_duration(self) -> None:
        total_out = 0.0
        for s in self.segments:
            src_dur = max(0.25, float(s.get("end_t", 0.0)) - float(s.get("start_t", 0.0)))
            spd = max(0.25, float(s.get("speed", 1.0)))
            total_out += max(0.25, src_dur / spd)
        self.total_dur_var.set(f"{len(self.segments)} segments  |  Est. Video Length: {total_out:.1f}s")

    def _refresh_segment_list(self) -> None:
        self.seg_listbox.delete(0, tk.END)
        for i, seg in enumerate(self.segments, start=1):
            spd = float(seg.get("speed", 1.0))
            zm = float(seg.get("zoom", 1.0))
            title = seg.get("title") or f"Segment {i}"
            self.seg_listbox.insert(tk.END, f"{i}. {title[:24]}  [{spd:g}x | {zm:g}x]")
        if self.selected_seg_idx is not None and 0 <= self.selected_seg_idx < len(self.segments):
            self.seg_listbox.selection_clear(0, tk.END)
            self.seg_listbox.selection_set(self.selected_seg_idx)
        self._update_total_duration()
        if self._on_segments_changed:
            self._on_segments_changed(self.segments)

    def _on_segment_selected(self, _event=None) -> None:
        sel = self.seg_listbox.curselection()
        if sel:
            self._select_segment(sel[0])

    def _select_segment(self, idx: int) -> None:
        if idx < 0 or idx >= len(self.segments):
            return
        self.selected_seg_idx = idx
        seg = self.segments[idx]
        self._suppress_sync = True
        self.speed_var.set(float(seg.get("speed", 1.0)))
        self.zoom_var.set(float(seg.get("zoom", 1.0)))
        self.show_anns_var.set(bool(seg.get("show_annotations", True)))
        self.show_banner_var.set(bool(seg.get("show_banner", True)))
        self._suppress_sync = False

        self._highlight_choice_buttons()
        self._update_segment_info()
        self.seg_listbox.selection_clear(0, tk.END)
        self.seg_listbox.selection_set(idx)
        self._render_preview()

    def _highlight_choice_buttons(self) -> None:
        cur_spd = round(self.speed_var.get(), 2)
        for spd, btn in self._speed_buttons.items():
            active = abs(spd - cur_spd) < 0.01
            btn.config(bg="#2563EB" if active else "#FFFFFF", fg="#FFFFFF" if active else "#0F172A")
        cur_zm = round(self.zoom_var.get(), 2)
        for z, btn in self._zoom_buttons.items():
            active = abs(z - cur_zm) < 0.01
            btn.config(bg="#2563EB" if active else "#FFFFFF", fg="#FFFFFF" if active else "#0F172A")

    def _update_segment_info(self) -> None:
        seg = self._current_segment()
        if not seg:
            self.seg_info_var.set("No segment selected.")
            return
        start_t = float(seg.get("start_t", 0.0))
        end_t = float(seg.get("end_t", 0.0))
        spd = max(0.25, float(seg.get("speed", 1.0)))
        out_dur = max(0.25, (end_t - start_t) / spd)
        self.seg_info_var.set(
            f"{seg.get('title', 'Step')}\n"
            f"Clip: {start_t:.1f}s – {end_t:.1f}s   →   Output: {out_dur:.1f}s ({spd:g}x)"
        )
        cx = float(seg.get("zoom_cx", 0.5))
        cy = float(seg.get("zoom_cy", 0.5))
        self.focus_info_var.set(f"Focus: ({cx:.2f}, {cy:.2f})")

    def set_speed(self, speed: float) -> None:
        seg = self._current_segment()
        if not seg:
            return
        seg["speed"] = float(speed)
        self.speed_var.set(float(speed))
        self._highlight_choice_buttons()
        self._update_segment_info()
        self._refresh_segment_list()

    def set_zoom(self, zoom: float) -> None:
        seg = self._current_segment()
        if not seg:
            return
        seg["zoom"] = float(zoom)
        self.zoom_var.set(float(zoom))
        self._highlight_choice_buttons()
        self._update_segment_info()
        self._refresh_segment_list()
        self._render_preview()

    def _on_zoom_slider(self) -> None:
        if self._suppress_sync:
            return
        seg = self._current_segment()
        if not seg:
            return
        seg["zoom"] = round(float(self.zoom_var.get()), 2)
        self._highlight_choice_buttons()
        self._update_segment_info()
        self._refresh_segment_list()
        self._render_preview()

    def _reset_focus(self) -> None:
        seg = self._current_segment()
        if not seg:
            return
        seg["zoom_cx"] = 0.5
        seg["zoom_cy"] = 0.5
        self._update_segment_info()
        if self._on_segments_changed:
            self._on_segments_changed(self.segments)
        self._render_preview()

    def _sync_segment_toggles(self) -> None:
        seg = self._current_segment()
        if not seg:
            return
        seg["show_annotations"] = bool(self.show_anns_var.get())
        seg["show_banner"] = bool(self.show_banner_var.get())
        if self._on_segments_changed:
            self._on_segments_changed(self.segments)
        self._render_preview()

    def apply_to_all(self) -> None:
        seg = self._current_segment()
        if not seg:
            return
        spd = float(seg.get("speed", 1.0))
        zm = float(seg.get("zoom", 1.0))
        anns = bool(seg.get("show_annotations", True))
        banner = bool(seg.get("show_banner", True))
        for item in self.segments:
            item["speed"] = spd
            item["zoom"] = zm
            item["show_annotations"] = anns
            item["show_banner"] = banner
        self._refresh_segment_list()
        self.export_status_var.set(f"Applied {spd:g}x speed & {zm:g}x zoom to all {len(self.segments)} segments.")

    def _on_preview_click(self, event) -> None:
        seg = self._current_segment()
        if not seg:
            return
        x0, y0, dw, dh = self._preview_box
        if dw <= 1 or dh <= 1:
            return
        rel_x = max(0.0, min(1.0, (event.x - x0) / dw))
        rel_y = max(0.0, min(1.0, (event.y - y0) / dh))
        # Map relative click back to full-frame coords if currently zoomed in
        zoom = max(1.0, float(seg.get("zoom", 1.0)))
        if zoom > 1.001:
            half_w = 0.5 / zoom
            half_h = 0.5 / zoom
            win_x1 = max(0.0, min(1.0 - 2 * half_w, float(seg.get("zoom_cx", 0.5)) - half_w))
            win_y1 = max(0.0, min(1.0 - 2 * half_h, float(seg.get("zoom_cy", 0.5)) - half_h))
            nx = win_x1 + rel_x * (2 * half_w)
            ny = win_y1 + rel_y * (2 * half_h)
        else:
            nx, ny = rel_x, rel_y
        seg["zoom_cx"] = round(max(0.05, min(0.95, nx)), 4)
        seg["zoom_cy"] = round(max(0.05, min(0.95, ny)), 4)
        self._update_segment_info()
        if self._on_segments_changed:
            self._on_segments_changed(self.segments)
        self._render_preview()

    def _render_preview(self) -> None:
        self.preview_canvas.delete("all")
        seg = self._current_segment()
        if not seg:
            return
        cw = max(160, self.preview_canvas.winfo_width() - 16)
        ch = max(120, self.preview_canvas.winfo_height() - 16)
        preview = render_segment_preview(
            self.project,
            self.video_meta,
            seg,
            zoom_progress=1.0,
            max_size=(cw, ch),
        )
        self._preview_photo = ImageTk.PhotoImage(preview)
        ox = max(4, (self.preview_canvas.winfo_width() - preview.width) // 2)
        oy = max(4, (self.preview_canvas.winfo_height() - preview.height) // 2)
        self._preview_box = (ox, oy, preview.width, preview.height)
        self.preview_canvas.create_image(ox, oy, anchor="nw", image=self._preview_photo)

        # Draw subtle zoom-focus reticle
        zoom = max(1.0, float(seg.get("zoom", 1.0)))
        cx = float(seg.get("zoom_cx", 0.5))
        cy = float(seg.get("zoom_cy", 0.5))
        if zoom > 1.001:
            half_w = 0.5 / zoom
            half_h = 0.5 / zoom
            win_x1 = max(0.0, min(1.0 - 2 * half_w, cx - half_w))
            win_y1 = max(0.0, min(1.0 - 2 * half_h, cy - half_h))
            rx = (cx - win_x1) / (2 * half_w)
            ry = (cy - win_y1) / (2 * half_h)
        else:
            rx, ry = cx, cy
        px = ox + rx * preview.width
        py = oy + ry * preview.height
        self.preview_canvas.create_oval(px - 10, py - 10, px + 10, py + 10, outline="#38BDF8", width=2)
        self.preview_canvas.create_line(px - 14, py, px + 14, py, fill="#38BDF8", width=1)
        self.preview_canvas.create_line(px, py - 14, px, py + 14, fill="#38BDF8", width=1)

    def export_video_dialog(self) -> None:
        if self._exporting:
            return
        if not self.segments:
            messagebox.showwarning("No Segments", "Nothing to export.", parent=self)
            return

        title = (self.project.get("meta", {}).get("title") or "Untitled_Guide").strip()
        safe = "".join(c if c.isalnum() or c in " -_" else "_" for c in title).strip() or "Untitled_Guide"
        out_path = filedialog.asksaveasfilename(
            parent=self,
            title="Export Walkthrough Video (.mp4 or .gif)",
            initialdir=EXPORTS_ROOT,
            initialfile=f"{safe}.mp4",
            defaultextension=".mp4",
            filetypes=[
                ("MP4 Video", "*.mp4"),
                ("Animated GIF", "*.gif"),
            ],
        )
        if not out_path:
            return
        self.start_video_export(out_path)

    def start_video_export(self, out_path: str, blocking: bool = False) -> None:
        """Render the edited timeline to MP4 (or GIF) with animated progress feedback."""
        self._exporting = True
        self.export_btn.config(state="disabled")
        self.video_block_anim.start("busy")
        self.export_status_var.set("Starting video render...")

        def _worker() -> None:
            tmp_mp4: Optional[str] = None
            try:
                ext = os.path.splitext(out_path)[1].lower()
                if ext == ".gif":
                    tmp_mp4 = os.path.splitext(out_path)[0] + "_tmp_render.mp4"
                    render_video(
                        self.project,
                        self.video_meta,
                        self.segments,
                        tmp_mp4,
                        out_gif_path=out_path,
                        progress_cb=lambda m: self._post_ui(self.export_status_var.set, m),
                    )
                    if os.path.exists(tmp_mp4):
                        try:
                            os.remove(tmp_mp4)
                        except OSError:
                            pass
                else:
                    render_video(
                        self.project,
                        self.video_meta,
                        self.segments,
                        out_path,
                        progress_cb=lambda m: self._post_ui(self.export_status_var.set, m),
                    )
                self._post_ui(self._on_export_done, True, out_path, "")
            except Exception as exc:
                if tmp_mp4 and os.path.exists(tmp_mp4):
                    try:
                        os.remove(tmp_mp4)
                    except OSError:
                        pass
                self._post_ui(self._on_export_done, False, out_path, str(exc))

        if blocking:
            _worker()
        else:
            threading.Thread(target=_worker, daemon=True).start()

    def _post_ui(self, fn: Callable[..., None], *args) -> None:
        if self._closed:
            return
        self._ui_queue.put((fn, args))

    def _drain_ui_queue(self) -> None:
        if self._closed:
            return
        while True:
            try:
                fn, args = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                if not self._closed:
                    fn(*args)
            except Exception:
                pass
        if not self._closed:
            try:
                self._ui_drain_after_id = self.after(30, self._drain_ui_queue)
            except (tk.TclError, RuntimeError):
                self._ui_drain_after_id = None

    def _on_export_done(self, ok: bool, out_path: str, err: str) -> None:
        self._exporting = False
        self.video_block_anim.stop()
        try:
            self.export_btn.config(state="normal")
        except tk.TclError:
            return
        if ok:
            self.export_status_var.set(f"Video saved: {out_path}")
            if messagebox.askyesno("Video Exported", f"Saved walkthrough video:\n\n{out_path}\n\nOpen it now?", parent=self):
                _open_file_cross_platform(out_path)
        else:
            self.export_status_var.set("Video export failed.")
            messagebox.showerror("Video Export Error", f"Failed to render video:\n{err}", parent=self)

    def _on_close(self) -> None:
        self._closed = True
        if self._ui_drain_after_id is not None:
            try:
                self.after_cancel(self._ui_drain_after_id)
            except (tk.TclError, RuntimeError):
                pass
            self._ui_drain_after_id = None
        self.video_block_anim.stop()
        self.destroy()


class StepGuideApp:
    """Main Tkinter Studio + Floating Mini Recorder Bar."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"{APP_NAME} v{__version__}")
        self.root.geometry("1360x860")
        self.root.minsize(1120, 680)
        self._closing = False
        self._update_in_progress = False
        self._settings = _load_user_settings()
        self._last_export_dir = EXPORTS_ROOT

        os.makedirs(PROJECTS_ROOT, exist_ok=True)
        os.makedirs(EXPORTS_ROOT, exist_ok=True)

        self._app_icon_photo: Optional[ImageTk.PhotoImage] = None
        self._topbar_logo_photo: Optional[ImageTk.PhotoImage] = None
        self._load_brand_icons()
        _apply_window_icon(self.root, self._app_icon_photo, is_root=True)

        self.session_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.session_dir = os.path.join(PROJECTS_ROOT, f"session_{self.session_id}")
        self.raw_dir = os.path.join(self.session_dir, "raw")
        self.autosave_path = os.path.join(self.session_dir, "autosave.json")
        os.makedirs(self.raw_dir, exist_ok=True)
        self._dirty = False
        self._saved_project_path: Optional[str] = None
        self._previous_recovery: dict = _load_recovery_state()

        self.project: dict = {
            "meta": {
                "title": "Untitled Guide",
                "subtitle": "",
                "objective": "",
                "author": "",
                "organization": "",
                "date": datetime.now().strftime("%Y-%m-%d"),
                "theme": "grey",
            },
            "steps": [],
        }

        self.selected_idx: Optional[int] = None
        self.auto_click_var = tk.BooleanVar(value=True)
        self.record_video_var = tk.BooleanVar(value=True)
        self.annotate_imm_var = tk.BooleanVar(value=True)
        self.auto_update_var = tk.BooleanVar(value=bool(self._settings.get("auto_update", True)))
        self.theme_var = tk.StringVar(value="grey")
        self._suppress_text_sync = False

        # Video recorder & editor state
        self.video_recorder: Optional[ScreenVideoRecorder] = None
        self.video_meta: Optional[dict] = None
        self.video_segments: Optional[list[dict]] = None
        self.video_editor_dialog: Optional[VideoEditorDialog] = None
        self.mini_block_anim: Optional[AnimatedBlockIndicator] = None
        self.studio_block_anim: Optional[AnimatedBlockIndicator] = None

        # Window/Tab lock state
        self._window_map: dict[str, Optional[dict]] = {"All Windows (Unlocked)": None}
        self.lock_display_var = tk.StringVar(value="All Windows (Unlocked)")
        self.lock_btn_text_var = tk.StringVar(value="🔒 Lock Current")
        self._last_external_window: Optional[dict] = None
        self._studio_lock_combo: Optional[ttk.Combobox] = None
        self._mini_lock_combo: Optional[ttk.Combobox] = None

        # Floating mini bar & QuickAnnotateDialog state
        self.mini_win: Optional[tk.Toplevel] = None
        self.mini_status_var = tk.StringVar(value="● REC  |  Steps: 0")
        self.mini_pause_btn: Optional[ttk.Button] = None
        self.quick_dialog: Optional[QuickAnnotateDialog] = None
        self._pre_dialog_paused = False

        # Thread-safe state shared with pynput listener & background worker threads
        self._ui_queue: queue.SimpleQueue = queue.SimpleQueue()
        self._bounds_lock = threading.Lock()
        self._excluded_rects: list[tuple[int, int, int, int]] = []
        self._quick_dialog_open = False
        self._capture_seq = 0

        self._build_ui()
        self._bind_bounds_tracking(self.root)
        self._refresh_excluded_bounds()

        self.listener = GlobalStepListener(
            on_capture=self._on_background_capture,
            is_excluded_point=self._is_point_inside_recorder,
            on_toggle_pause=lambda: self._post_ui(self.toggle_pause),
        )
        self.listener.capture_on_click = self.auto_click_var.get()
        self.listener.locked_window = None
        self.listener.start()
        self._refresh_window_list()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._ui_drain_after_id: Optional[str] = self.root.after(25, self._drain_ui_queue)
        self._recovery_after_id: Optional[str] = self.root.after(350, self._check_crash_recovery)
        self._startup_update_after_id: Optional[str] = self.root.after(1500, self._schedule_startup_update_check)
        self._mark_recovery_state(clean_exit=False)

    def _load_brand_icons(self) -> None:
        logo_png = _asset_path("logo.png")
        if os.path.exists(logo_png):
            try:
                img = Image.open(logo_png).convert("RGBA")
                self._app_icon_photo = ImageTk.PhotoImage(img)
                self._topbar_logo_photo = ImageTk.PhotoImage(img.resize((26, 26), Image.Resampling.LANCZOS))
            except Exception:
                self._app_icon_photo = None
                self._topbar_logo_photo = None

    # ------------------------------------------------------------------ UI Setup
    def _build_ui(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        # --- Top Action Bar ---
        topbar = tk.Frame(self.root, bg="#1E293B", padx=12, pady=8)
        topbar.pack(fill="x")

        if self._topbar_logo_photo is not None:
            tk.Label(topbar, image=self._topbar_logo_photo, bg="#1E293B").pack(side="left", padx=(0, 8))

        tk.Label(
            topbar,
            text=APP_NAME,
            bg="#1E293B",
            fg="#FFFFFF",
            font=(UI_FONT, 12, "bold"),
        ).pack(side="left", padx=(0, 10))

        self.rec_btn = tk.Button(
            topbar,
            text="● Start Recording",
            bg="#DC2626",
            fg="#FFFFFF",
            activebackground="#B91C1C",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=10,
            pady=5,
            cursor="hand2",
            command=self.start_recording,
        )
        self.rec_btn.pack(side="left", padx=3)

        tk.Button(
            topbar,
            text="📸 Snap (3s)",
            bg="#334155",
            fg="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=8,
            pady=5,
            cursor="hand2",
            command=self.manual_clean_snap_with_hide,
        ).pack(side="left", padx=3)

        tk.Button(
            topbar,
            text="📂 Import",
            bg="#334155",
            fg="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=8,
            pady=5,
            cursor="hand2",
            command=self.import_screenshots,
        ).pack(side="left", padx=3)

        tk.Button(
            topbar,
            text="🎬 Video Editor",
            bg="#4F46E5",
            fg="#FFFFFF",
            activebackground="#4338CA",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=9,
            pady=5,
            cursor="hand2",
            command=self.open_video_editor,
        ).pack(side="left", padx=3)

        # Right side of topbar
        tk.Button(
            topbar,
            text="Save PDF (.pdf)",
            bg="#16A34A",
            fg="#FFFFFF",
            activebackground="#15803D",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=9,
            pady=5,
            cursor="hand2",
            command=self.save_pdf,
        ).pack(side="right", padx=3)

        tk.Button(
            topbar,
            text="Save Word (.docx)",
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=9,
            pady=5,
            cursor="hand2",
            command=self.save_word,
        ).pack(side="right", padx=3)

        tk.Button(
            topbar,
            text="Export All...",
            bg="#0F766E",
            fg="#FFFFFF",
            activebackground="#115E59",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=8,
            pady=5,
            cursor="hand2",
            command=self.export_all,
        ).pack(side="right", padx=3)

        # --- Recording Controls & Window Lock Strip ---
        ctrl_bar = tk.Frame(self.root, bg="#0F172A", padx=10, pady=6)
        ctrl_bar.pack(fill="x")

        tk.Checkbutton(
            ctrl_bar,
            text="Record Every Click",
            variable=self.auto_click_var,
            bg="#0F172A",
            fg="#E2E8F0",
            selectcolor="#1E293B",
            activebackground="#0F172A",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            command=self._sync_auto_click,
        ).pack(side="left", padx=(0, 6))

        tk.Checkbutton(
            ctrl_bar,
            text="Record Video",
            variable=self.record_video_var,
            bg="#0F172A",
            fg="#E2E8F0",
            selectcolor="#1E293B",
            activebackground="#0F172A",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
        ).pack(side="left", padx=(0, 6))

        tk.Checkbutton(
            ctrl_bar,
            text="Annotate Immediately on Capture",
            variable=self.annotate_imm_var,
            bg="#0F172A",
            fg="#E2E8F0",
            selectcolor="#1E293B",
            activebackground="#0F172A",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
        ).pack(side="left", padx=(0, 8))

        tk.Label(
            ctrl_bar,
            text="Lock:",
            bg="#0F172A",
            fg="#CBD5E1",
            font=(UI_FONT, 8, "bold"),
        ).pack(side="left", padx=(0, 4))

        self._studio_lock_combo = ttk.Combobox(
            ctrl_bar,
            textvariable=self.lock_display_var,
            state="readonly",
            width=20,
            postcommand=self._refresh_window_list,
        )
        self._studio_lock_combo.pack(side="left", padx=(0, 3))
        self._studio_lock_combo.bind("<<ComboboxSelected>>", self._on_window_selected)

        ttk.Button(ctrl_bar, text="↻", width=3, command=self._refresh_window_list).pack(side="left", padx=2)
        ttk.Button(
            ctrl_bar,
            textvariable=self.lock_btn_text_var,
            command=self.toggle_lock_current,
        ).pack(side="left", padx=3)

        tk.Button(
            ctrl_bar,
            text="Open Project",
            bg="#334155",
            fg="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
            command=self.load_project,
        ).pack(side="right", padx=2)

        tk.Button(
            ctrl_bar,
            text="Save Project",
            bg="#334155",
            fg="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
            command=self.save_project,
        ).pack(side="right", padx=2)

        # --- Helper Banner ---
        hint = tk.Label(
            self.root,
            text="Hotkeys while recording: F8 = Clean Full-Screen Snap (no overlay, menus stay open)  |  F9 = Snap with Cursor Marker  |  F10 = Pause/Resume  |  Lock a window to ignore clicks elsewhere.",
            bg="#E2E8F0",
            fg="#0F172A",
            font=(UI_FONT, 9),
            anchor="w",
            padx=12,
            pady=5,
        )
        hint.pack(fill="x")

        # --- Main 3-Pane Split ---
        paned = tk.PanedWindow(self.root, orient="horizontal", sashwidth=5, bg="#CBD5E1")
        paned.pack(fill="both", expand=True)

        # 1. Left: Steps List
        left_frame = tk.Frame(paned, bg="#F8FAFC", width=260)
        paned.add(left_frame, minsize=220)

        tk.Label(
            left_frame,
            text="Recorded Steps",
            bg="#F8FAFC",
            fg="#0F172A",
            font=(UI_FONT, 10, "bold"),
            anchor="w",
            padx=10,
            pady=8,
        ).pack(fill="x")

        list_wrap = tk.Frame(left_frame, bg="#F8FAFC", padx=8)
        list_wrap.pack(fill="both", expand=True)

        self.steps_listbox = tk.Listbox(
            list_wrap,
            font=(UI_FONT, 10),
            activestyle="none",
            selectbackground="#DC2626",
            selectforeground="#FFFFFF",
            relief="solid",
            bd=1,
        )
        sb = ttk.Scrollbar(list_wrap, orient="vertical", command=self.steps_listbox.yview)
        self.steps_listbox.config(yscrollcommand=sb.set)
        self.steps_listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.steps_listbox.bind("<<ListboxSelect>>", self._on_step_selected)

        step_btns = tk.Frame(left_frame, bg="#F8FAFC", padx=8, pady=8)
        step_btns.pack(fill="x")
        step_btns.columnconfigure((0, 1, 2), weight=1)
        ttk.Button(step_btns, text="▲ Up", width=7, command=lambda: self.move_step(-1)).grid(row=0, column=0, padx=2, pady=2, sticky="ew")
        ttk.Button(step_btns, text="▼ Down", width=7, command=lambda: self.move_step(1)).grid(row=0, column=1, padx=2, pady=2, sticky="ew")
        ttk.Button(step_btns, text="🗑 Delete", width=8, command=self.delete_step).grid(row=0, column=2, padx=2, pady=2, sticky="ew")
        tk.Button(
            step_btns,
            text="💾 Save Step As...",
            bg="#334155",
            fg="#FFFFFF",
            activebackground="#1E293B",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=8,
            pady=5,
            cursor="hand2",
            command=self.save_current_step_as,
        ).grid(row=1, column=0, columnspan=3, padx=2, pady=(6, 0), sticky="ew")

        # 2. Center: Annotation Toolbar + Canvas
        self.canvas_pane = AnnotatedCanvasPane(
            paned,
            step_getter=self._get_selected_step,
            step_number_getter=lambda: (self.selected_idx + 1) if self.selected_idx is not None else 1,
            dialog_parent=self.root,
            compact=False,
            on_change=self._on_project_mutated,
        )
        paned.add(self.canvas_pane, minsize=560)

        # 3. Right: Step Text & Document Metadata Tabs
        right_frame = tk.Frame(paned, bg="#F8FAFC", width=340)
        paned.add(right_frame, minsize=300)

        nb = ttk.Notebook(right_frame)
        nb.pack(fill="both", expand=True, padx=6, pady=6)

        step_tab = tk.Frame(nb, bg="#F8FAFC", padx=8, pady=8)
        meta_tab = tk.Frame(nb, bg="#F8FAFC", padx=8, pady=8)
        nb.add(step_tab, text="Step Details")
        nb.add(meta_tab, text="Document & Theme")

        # --- Step Details Tab ---
        tk.Label(step_tab, text="Step Title:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.step_title_var = tk.StringVar()
        self.step_title_entry = ttk.Entry(step_tab, textvariable=self.step_title_var)
        self.step_title_entry.pack(fill="x", pady=(2, 8))
        self.step_title_var.trace_add("write", lambda *_: self._save_current_step_fields())

        nav_hdr = tk.Frame(step_tab, bg="#F8FAFC")
        nav_hdr.pack(fill="x")
        tk.Label(nav_hdr, text="Menu / Navigation Path:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(side="left")
        ttk.Button(nav_hdr, text="Insert ➡", width=9, command=self._insert_arrow_symbol).pack(side="right")

        self.step_nav_var = tk.StringVar()
        self.step_nav_entry = ttk.Entry(step_tab, textvariable=self.step_nav_var)
        self.step_nav_entry.pack(fill="x", pady=(2, 8))
        self.step_nav_var.trace_add("write", lambda *_: self._save_current_step_fields())

        tk.Label(step_tab, text="Instruction / Description:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.step_desc_text = scrolledtext.ScrolledText(step_tab, height=6, font=(UI_FONT, 10), wrap="word")
        self.step_desc_text.pack(fill="x", pady=(2, 8))
        self.step_desc_text.bind("<KeyRelease>", lambda _e: self._save_current_step_fields())

        tk.Label(step_tab, text="Optional Note / Tip Box:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.step_note_text = scrolledtext.ScrolledText(step_tab, height=4, font=(UI_FONT, 10), wrap="word")
        self.step_note_text.pack(fill="x", pady=(2, 8))
        self.step_note_text.bind("<KeyRelease>", lambda _e: self._save_current_step_fields())

        tk.Label(
            step_tab,
            text=(
                "Annotation Tips:\n"
                "• Drag '#📦 Numbered Box' to highlight & auto-number\n"
                "• Drag '↗ Arrow' for crisp Red Arrows\n"
                "• Drag '✂ Crop' to zoom into any dialog or panel\n"
                "• Click '💬 Callout' to place a text label on screen"
            ),
            bg="#F1F5F9",
            fg="#334155",
            justify="left",
            font=(UI_FONT, 9),
            padx=8,
            pady=8,
        ).pack(fill="x", pady=(8, 0))

        # --- Document Metadata & Theme Tab ---
        self.meta_vars: dict[str, tk.StringVar] = {}
        for key, label in [
            ("title", "Title:"),
            ("subtitle", "Subtitle:"),
            ("author", "Author:"),
            ("organization", "Organization:"),
            ("date", "Date:"),
        ]:
            tk.Label(meta_tab, text=label, bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
            var = tk.StringVar(value=self.project["meta"].get(key, ""))
            self.meta_vars[key] = var
            ttk.Entry(meta_tab, textvariable=var).pack(fill="x", pady=(2, 8))
            var.trace_add("write", lambda *_a, k=key: self._sync_meta(k))

        tk.Label(meta_tab, text="Objective / Summary:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w")
        self.meta_obj_text = scrolledtext.ScrolledText(meta_tab, height=4, font=(UI_FONT, 10), wrap="word")
        self.meta_obj_text.insert("1.0", self.project["meta"].get("objective", ""))
        self.meta_obj_text.pack(fill="x", pady=(2, 8))
        self.meta_obj_text.bind("<KeyRelease>", lambda _e: self._sync_objective())

        tk.Label(meta_tab, text="PDF / Document Theme:", bg="#F8FAFC", font=(UI_FONT, 9, "bold")).pack(anchor="w", pady=(4, 2))
        theme_row = tk.Frame(meta_tab, bg="#F8FAFC")
        theme_row.pack(fill="x")
        tk.Radiobutton(
            theme_row,
            text="Grey Background (Recommended)",
            variable=self.theme_var,
            value="grey",
            bg="#F8FAFC",
            command=self._sync_theme,
        ).pack(anchor="w")
        tk.Radiobutton(
            theme_row,
            text="Clean White Background",
            variable=self.theme_var,
            value="white",
            bg="#F8FAFC",
            command=self._sync_theme,
        ).pack(anchor="w")

        # Bottom Status Bar + Animated Block Indicator + Update Controls
        status_bar = tk.Frame(self.root, bg="#0F172A")
        status_bar.pack(fill="x", side="bottom")

        self.studio_block_anim = AnimatedBlockIndicator(status_bar, bg="#0F172A")
        self.studio_block_anim.pack(side="left", padx=(8, 0), pady=2)

        self.status_var = tk.StringVar(value="Ready.")
        tk.Label(
            status_bar,
            textvariable=self.status_var,
            bg="#0F172A",
            fg="#E2E8F0",
            anchor="w",
            padx=8,
            pady=4,
            font=(UI_FONT, 9),
        ).pack(side="left", fill="x", expand=True)

        tk.Button(
            status_bar,
            text="↻ Check Updates",
            bg="#1E293B",
            fg="#E2E8F0",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            relief="flat",
            padx=8,
            pady=2,
            cursor="hand2",
            command=self.check_updates_now,
        ).pack(side="right", padx=(4, 8), pady=2)

        tk.Checkbutton(
            status_bar,
            text="Auto-update on launch",
            variable=self.auto_update_var,
            bg="#0F172A",
            fg="#CBD5E1",
            selectcolor="#1E293B",
            activebackground="#0F172A",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8),
            command=self._toggle_auto_update,
        ).pack(side="right", padx=6)

        tk.Label(
            status_bar,
            text=f"v{__version__}",
            bg="#0F172A",
            fg="#94A3B8",
            font=(UI_FONT, 8),
            padx=6,
        ).pack(side="right")

    # ------------------------------------------------------------------ Window Lock & Controls
    def _is_own_window(self, win: dict) -> bool:
        title = (win.get("title") or "").strip().lower()
        if APP_NAME.lower() in title or title == "recording":
            return True
        win_id = _normalize_win_id(str(win.get("win_id") or ""))
        if win_id:
            for w in (self.root, self.mini_win, self.quick_dialog, self.video_editor_dialog):
                if w is None:
                    continue
                try:
                    candidates = {_normalize_win_id(hex(w.winfo_id())), str(w.winfo_id())}
                    try:
                        frame_id = _normalize_win_id(str(w.wm_frame() or ""))
                        if frame_id and frame_id != "none":
                            candidates.add(frame_id)
                    except tk.TclError:
                        pass
                    if win_id in candidates:
                        return True
                except tk.TclError:
                    pass
        return False

    def _format_window_label(self, win: dict) -> str:
        app = (win.get("app") or "Window").strip()
        title = (win.get("title") or "").strip()
        win_id = (win.get("win_id") or "").strip()
        if title:
            return f"{app} — {title[:42]}"
        return f"{app} ({win_id})" if win_id else app

    def _refresh_window_list(self) -> None:
        try:
            windows = list_open_windows()
        except Exception:
            windows = []

        mapping: dict[str, Optional[dict]] = {"All Windows (Unlocked)": None}
        seen_counts: dict[str, int] = {}
        for win in windows:
            if self._is_own_window(win):
                continue
            base_lbl = self._format_window_label(win)
            cnt = seen_counts.get(base_lbl, 0) + 1
            seen_counts[base_lbl] = cnt
            lbl = base_lbl if cnt == 1 else f"{base_lbl} #{cnt}"
            mapping[lbl] = win

        locked = self.listener.locked_window if hasattr(self, "listener") else None
        if locked is not None and locked not in mapping.values():
            lbl = self._format_window_label(locked)
            if lbl not in mapping:
                mapping[lbl] = locked

        self._window_map = mapping
        labels = list(mapping.keys())
        for combo in (self._studio_lock_combo, self._mini_lock_combo):
            if combo is not None:
                try:
                    combo["values"] = labels
                except tk.TclError:
                    pass

    def _on_window_selected(self, _event=None) -> None:
        lbl = self.lock_display_var.get()
        win = self._window_map.get(lbl)
        self._set_locked_window(win)

    def _set_locked_window(self, win: Optional[dict]) -> None:
        self.listener.locked_window = win
        if win is None:
            self.lock_display_var.set("All Windows (Unlocked)")
            self.lock_btn_text_var.set("🔒 Lock Current")
            self.status_var.set("Window lock cleared — recording all windows.")
        else:
            lbl = None
            for k, v in self._window_map.items():
                if v == win:
                    lbl = k
                    break
            if lbl is None:
                lbl = self._format_window_label(win)
                self._window_map[lbl] = win
                self._refresh_window_list()
            self.lock_display_var.set(lbl)
            app_short = (win.get("app") or "Window")[:16]
            self.lock_btn_text_var.set(f"🔓 Unlock ({app_short})")
            self.status_var.set(f"Locked recording to: {lbl}")
        self._update_mini_status()

    def _remember_external_window(self, _event=None) -> None:
        try:
            win = get_active_window_info()
            if win and not self._is_own_window(win) and (win.get("title") or win.get("win_id") or win.get("app") != "Desktop"):
                self._last_external_window = win
        except Exception:
            pass

    def toggle_lock_current(self) -> None:
        if self.listener.locked_window is not None:
            self._set_locked_window(None)
            return

        candidate: Optional[dict] = None
        try:
            active = get_active_window_info()
            if active and not self._is_own_window(active) and (active.get("title") or active.get("win_id")):
                candidate = active
        except Exception:
            pass

        if candidate is None and self._last_external_window is not None:
            candidate = self._last_external_window

        if candidate is not None:
            self._set_locked_window(candidate)
            return

        # Fall back to a 2s pick so user can click their target window
        self.status_var.set("Click your target window within 2 seconds to lock...")
        self.root.after(2000, self._finish_delayed_lock)

    def _finish_delayed_lock(self) -> None:
        try:
            active = get_active_window_info()
            if active and not self._is_own_window(active) and (active.get("title") or active.get("win_id")):
                self._set_locked_window(active)
                return
        except Exception:
            pass
        self._refresh_window_list()
        self.status_var.set("Could not detect an external window; choose one from 'Lock to Window'.")

    # ------------------------------------------------------------------ Recording
    def _sync_auto_click(self) -> None:
        self.listener.capture_on_click = self.auto_click_var.get()
        state = "ON" if self.listener.capture_on_click else "OFF (Hotkeys only)"
        self.status_var.set(f"Record Every Click: {state}")
        self._update_mini_status()

    def _sync_theme(self) -> None:
        self.project["meta"]["theme"] = self.theme_var.get()
        self._on_project_mutated()

    def _is_video_capture_allowed(self) -> bool:
        if not self.listener.recording or self.listener.paused or self._quick_dialog_open:
            return False
        if self.listener.locked_window is not None:
            try:
                return is_window_match(get_active_window_info(), self.listener.locked_window)
            except Exception:
                return False
        return True

    def _video_monitor_point(self) -> Optional[tuple[int, int]]:
        try:
            cx, cy = self.listener._mouse_ctrl.position
            return int(cx), int(cy)
        except Exception:
            return None

    def _extract_step_coords(self, step: dict) -> tuple[Optional[int], Optional[int]]:
        for ann in step.get("annotations") or []:
            if "x" in ann and "y" in ann:
                return int(ann["x"]), int(ann["y"])
            if "x1" in ann and "x2" in ann and "y1" in ann and "y2" in ann:
                return int((ann["x1"] + ann["x2"]) / 2), int((ann["y1"] + ann["y2"]) / 2)
        return None, None

    def _bind_bounds_tracking(self, win: tk.Misc) -> None:
        for ev in ("<Configure>", "<Map>", "<Unmap>", "<Destroy>"):
            try:
                win.bind(ev, lambda _e: self._refresh_excluded_bounds(), add="+")
            except tk.TclError:
                pass

    def _refresh_excluded_bounds(self) -> None:
        """Compute visible StepGuide window bounds on the Tk main thread for lock-free thread checks."""
        if self._closing:
            with self._bounds_lock:
                self._excluded_rects = []
            return
        rects: list[tuple[int, int, int, int]] = []
        for win in (self.root, self.mini_win, self.quick_dialog, self.video_editor_dialog):
            if win is None:
                continue
            try:
                if not win.winfo_exists():
                    continue
                if win.state() not in ("normal", "zoomed") or not win.winfo_viewable():
                    continue
                wx, wy = win.winfo_rootx(), win.winfo_rooty()
                ww, wh = win.winfo_width(), win.winfo_height()
                if ww > 1 and wh > 1:
                    rects.append((wx, wy, wx + ww, wy + wh))
            except tk.TclError:
                continue
        with self._bounds_lock:
            self._excluded_rects = rects

    def _is_point_inside_recorder(self, x: int, y: int) -> bool:
        """Thread-safe check preventing clicks on StepGuide windows from being recorded."""
        with self._bounds_lock:
            for x1, y1, x2, y2 in self._excluded_rects:
                if x1 <= x <= x2 and y1 <= y <= y2:
                    return True
        return False

    def _update_mini_status(self) -> None:
        n = len(self.project["steps"])
        prefix = "⏸ PAUSED" if self.listener.paused else "● REC"
        lock_tag = f" 🔒 {self.listener.locked_window.get('app', 'Locked')[:12]}" if self.listener.locked_window else ""
        click_tag = "" if self.listener.capture_on_click else " [Keys Only]"
        self.mini_status_var.set(f"{prefix}  |  Steps: {n}{lock_tag}{click_tag}")

    def start_recording(self) -> None:
        """Minimize studio to a compact floating mini bar and begin capturing."""
        self.listener.capture_on_click = self.auto_click_var.get()
        self.listener.paused = False
        self.listener.recording = True
        if self.record_video_var.get():
            frames_dir = os.path.join(PROJECTS_ROOT, f"session_{self.session_id}", f"video_{int(time.time())}")
            self.video_recorder = ScreenVideoRecorder(
                target_fps=9.0,
                is_allowed_cb=self._is_video_capture_allowed,
                monitor_point_cb=self._video_monitor_point,
            )
            self.video_recorder.start(frames_dir)
        self.root.withdraw()
        self._show_mini_bar()
        self.root.update_idletasks()
        self._refresh_excluded_bounds()

    def stop_recording(self) -> None:
        """Stop capturing and return to the full Studio Editor."""
        self.listener.recording = False
        self.listener.paused = False
        if self.video_recorder is not None:
            try:
                self.video_meta = self.video_recorder.stop()
            except Exception:
                self.video_meta = None
            self.video_recorder = None
            self.video_segments = None
        if self.mini_block_anim is not None:
            self.mini_block_anim.stop()
            self.mini_block_anim = None
        if self.mini_win is not None:
            try:
                self.mini_win.destroy()
            except tk.TclError:
                pass
            self.mini_win = None
            self._mini_lock_combo = None
        self.root.deiconify()
        self.root.lift()
        self.root.update_idletasks()
        self._refresh_excluded_bounds()
        self._refresh_steps_list()
        if self.project["steps"] and self.selected_idx is None:
            self._select_step(0)
        vid_note = ""
        if self.video_meta and self.video_meta.get("frames"):
            vid_note = f" + {len(self.video_meta['frames'])} video frames"
        self.status_var.set(f"Recording stopped. {len(self.project['steps'])} steps{vid_note} ready.")

    def toggle_pause(self) -> None:
        if not self.listener.recording or self.quick_dialog is not None:
            return
        self.listener.paused = not self.listener.paused
        if self.video_recorder is not None:
            if self.listener.paused:
                self.video_recorder.pause()
            else:
                self.video_recorder.resume()
        if self.mini_block_anim is not None:
            self.mini_block_anim.set_paused(self.listener.paused)
        self._update_mini_status()
        if self.mini_pause_btn:
            self.mini_pause_btn.config(text="▶ Resume (F10)" if self.listener.paused else "⏸ Pause (F10)")

    def _show_mini_bar(self) -> None:
        if self.mini_win is not None:
            return
        win = tk.Toplevel(self.root)
        win.title("Recording")
        win.attributes("-topmost", True)
        win.resizable(False, False)
        win.configure(bg="#0F172A")
        _apply_window_icon(win, self._app_icon_photo)
        win.bind("<Enter>", self._remember_external_window)

        sw = win.winfo_screenwidth()
        win.geometry(f"+{max(20, sw - 690)}+16")

        self._update_mini_status()

        row1 = tk.Frame(win, bg="#0F172A")
        row1.pack(fill="x", padx=6, pady=(6, 2))

        self.mini_block_anim = AnimatedBlockIndicator(row1, bg="#0F172A")
        self.mini_block_anim.pack(side="left", padx=(2, 2))
        self.mini_block_anim.set_paused(self.listener.paused)

        tk.Label(
            row1,
            textvariable=self.mini_status_var,
            bg="#0F172A",
            fg="#F87171",
            font=(UI_FONT, 10, "bold"),
            padx=6,
        ).pack(side="left")

        ttk.Button(
            row1,
            text="📸 Clean Snap (F8)",
            command=self.listener.capture_clean_fullscreen,
        ).pack(side="left", padx=2)

        ttk.Button(
            row1,
            text="🎯 Snap+Cursor (F9)",
            command=self.listener.capture_manual_at_cursor,
        ).pack(side="left", padx=2)

        self.mini_pause_btn = ttk.Button(
            row1,
            text="⏸ Pause (F10)",
            command=self.toggle_pause,
        )
        self.mini_pause_btn.pack(side="left", padx=2)

        tk.Button(
            row1,
            text="⏹ Finish & Edit",
            bg="#16A34A",
            fg="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.stop_recording,
        ).pack(side="right", padx=(6, 2))

        # Row 2: Live Click Toggle, Annotate Immediately Toggle, Window Lock Selector
        row2 = tk.Frame(win, bg="#1E293B", padx=6, pady=4)
        row2.pack(fill="x", padx=6, pady=(2, 6))

        tk.Checkbutton(
            row2,
            text="Record Every Click",
            variable=self.auto_click_var,
            bg="#1E293B",
            fg="#E2E8F0",
            selectcolor="#0F172A",
            activebackground="#1E293B",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            command=self._sync_auto_click,
        ).pack(side="left", padx=(0, 6))

        tk.Checkbutton(
            row2,
            text="Record Video",
            variable=self.record_video_var,
            bg="#1E293B",
            fg="#E2E8F0",
            selectcolor="#0F172A",
            activebackground="#1E293B",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
        ).pack(side="left", padx=(0, 6))

        tk.Checkbutton(
            row2,
            text="Annotate Immediately",
            variable=self.annotate_imm_var,
            bg="#1E293B",
            fg="#E2E8F0",
            selectcolor="#0F172A",
            activebackground="#1E293B",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
        ).pack(side="left", padx=(0, 8))

        tk.Label(
            row2,
            text="Lock:",
            bg="#1E293B",
            fg="#CBD5E1",
            font=(UI_FONT, 8, "bold"),
        ).pack(side="left", padx=(0, 4))

        self._mini_lock_combo = ttk.Combobox(
            row2,
            textvariable=self.lock_display_var,
            state="readonly",
            width=22,
            postcommand=self._refresh_window_list,
        )
        self._mini_lock_combo.pack(side="left", padx=2)
        self._mini_lock_combo.bind("<<ComboboxSelected>>", self._on_window_selected)
        self._refresh_window_list()

        ttk.Button(row2, text="↻", width=3, command=self._refresh_window_list).pack(side="left", padx=2)
        ttk.Button(
            row2,
            textvariable=self.lock_btn_text_var,
            command=self.toggle_lock_current,
        ).pack(side="left", padx=2)

        win.protocol("WM_DELETE_WINDOW", self.stop_recording)
        self.mini_win = win
        self._bind_bounds_tracking(win)
        win.update_idletasks()
        self._refresh_excluded_bounds()

    def manual_clean_snap_with_hide(self) -> None:
        """Hide Studio, wait 3s so user can open a menu, and take a clean full-screen shot."""
        self.root.withdraw()
        self._refresh_excluded_bounds()
        self.root.after(3000, self._finish_delayed_snap)

    def _finish_delayed_snap(self) -> None:
        if self._closing:
            return
        self.listener.capture_clean_fullscreen()
        self.root.deiconify()
        self.root.lift()
        self.root.update_idletasks()
        self._refresh_excluded_bounds()

    def import_screenshots(self) -> None:
        """Import existing PNG/JPG screenshots as steps."""
        paths = filedialog.askopenfilenames(
            title="Select Screenshots to Build Guide",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp *.webp"), ("All files", "*.*")],
        )
        if not paths:
            return

        for p in paths:
            ts = int(time.time() * 1000)
            dest = os.path.join(self.raw_dir, f"import_{ts}_{os.path.basename(p)}")
            shutil.copy2(p, dest)
            idx = len(self.project["steps"]) + 1
            self.project["steps"].append(
                {
                    "title": f"Step {idx}",
                    "menu_path": "",
                    "description": "",
                    "note": "",
                    "raw_path": dest,
                    "annotations": [],
                    "crop": None,
                }
            )
            time.sleep(0.002)

        self._refresh_steps_list()
        self._select_step(len(self.project["steps"]) - len(paths))
        self._on_project_mutated()
        self.status_var.set(f"Imported {len(paths)} screenshot(s). Crop and add red arrows / numbered boxes!")

    def _on_background_capture(self, img: Image.Image, ann: Optional[dict], win_info: dict[str, str]) -> None:
        """Called from pynput listener thread; saves raw image and dispatches to UI thread."""
        if self._quick_dialog_open or self._closing:
            return
        ts = int(time.time() * 1000)
        with self._bounds_lock:
            self._capture_seq += 1
            seq = self._capture_seq
        raw_path = os.path.join(self.raw_dir, f"raw_{ts}_{seq}.png")
        img.save(raw_path, format="PNG")
        self._post_ui(self._handle_captured_step, raw_path, ann, win_info)

    def _build_captured_step(self, raw_path: str, ann: Optional[dict], win_info: dict[str, str], idx: int) -> dict:
        app_name = win_info.get("app") or "Desktop"
        win_title = win_info.get("title") or ""

        anns: list[dict] = []
        if ann is not None:
            ann_copy = dict(ann)
            ann_copy["label"] = str(idx)
            anns.append(ann_copy)
            if ann_copy.get("kind") == "drag":
                title = f"Select region in {app_name}"
                desc = f"Click and drag to select the area of interest in {app_name}."
            elif ann_copy.get("button") == "right":
                title = f"Right-click in {app_name}"
                desc = f"Right-click on the highlighted element in {app_name}."
            else:
                title = f"Click in {app_name}"
                desc = f"Click the highlighted control in {app_name}."
        else:
            title = f"Action in {app_name}"
            desc = f"Follow the highlighted step in {app_name}."

        if win_title and app_name.lower() not in win_title.lower():
            desc += f" ({win_title[:65]})"

        return {
            "title": title,
            "menu_path": "",
            "description": desc,
            "note": "",
            "raw_path": raw_path,
            "annotations": anns,
            "crop": None,
        }

    def _handle_captured_step(self, raw_path: str, ann: Optional[dict], win_info: dict[str, str]) -> None:
        if self.quick_dialog is not None:
            return

        next_idx = len(self.project["steps"]) + 1
        step = self._build_captured_step(raw_path, ann, win_info, next_idx)

        if self.annotate_imm_var.get():
            self.open_quick_annotate_dialog(step, next_idx)
        else:
            self._commit_step(step)

    def open_quick_annotate_dialog(self, step: dict, step_number: int) -> QuickAnnotateDialog:
        """Open the modal QuickAnnotateDialog for immediate step annotation."""
        self._pre_dialog_paused = self.listener.paused
        self.listener.paused = True
        self._quick_dialog_open = True
        if self.video_recorder is not None:
            self.video_recorder.pause()
        if self.mini_block_anim is not None:
            self.mini_block_anim.set_paused(True)
        self._update_mini_status()

        dlg = QuickAnnotateDialog(
            parent=self.root,
            step=step,
            step_number=step_number,
            on_keep=self._on_quick_keep,
            on_discard=self._on_quick_discard,
            icon_photo=self._app_icon_photo,
            project_meta=self.project.get("meta", {}),
        )
        self.quick_dialog = dlg
        self._bind_bounds_tracking(dlg)
        self._refresh_excluded_bounds()
        return dlg

    def _on_quick_keep(self, step: dict) -> None:
        self.quick_dialog = None
        self._quick_dialog_open = False
        self._refresh_excluded_bounds()
        self.listener.paused = self._pre_dialog_paused
        if self.video_recorder is not None and not self.listener.paused:
            self.video_recorder.resume()
        if self.mini_block_anim is not None:
            self.mini_block_anim.set_paused(self.listener.paused)
        if self.mini_pause_btn:
            self.mini_pause_btn.config(text="▶ Resume (F10)" if self.listener.paused else "⏸ Pause (F10)")
        self._commit_step(step)

    def _on_quick_discard(self, step: dict) -> None:
        self.quick_dialog = None
        self._quick_dialog_open = False
        self._refresh_excluded_bounds()
        self.listener.paused = self._pre_dialog_paused
        if self.video_recorder is not None and not self.listener.paused:
            self.video_recorder.resume()
        if self.mini_block_anim is not None:
            self.mini_block_anim.set_paused(self.listener.paused)
        if self.mini_pause_btn:
            self.mini_pause_btn.config(text="▶ Resume (F10)" if self.listener.paused else "⏸ Pause (F10)")
        raw_path = step.get("raw_path", "")
        if raw_path and raw_path.startswith(self.raw_dir) and os.path.exists(raw_path):
            try:
                os.remove(raw_path)
            except OSError:
                pass
        self._update_mini_status()
        self.status_var.set("Captured step discarded.")

    def _commit_step(self, step: dict) -> None:
        self.project["steps"].append(step)
        idx = len(self.project["steps"])
        if self.video_recorder is not None:
            mx, my = self._extract_step_coords(step)
            self.video_recorder.record_step_marker(idx, x=mx, y=my, local_coords=True)
        self.video_segments = None
        self._update_mini_status()
        self._refresh_steps_list()
        self._select_step(idx - 1)
        self._on_project_mutated()
        self.status_var.set(f"Captured Step {idx}: {step.get('title', '')}")

    def _mark_recovery_state(self, clean_exit: bool, pending_restore: bool = False) -> None:
        try:
            payload = {
                "session_id": self.session_id,
                "session_dir": self.session_dir,
                "autosave_path": self.autosave_path,
                "saved_project_path": self._saved_project_path,
                "step_count": len(self.project.get("steps") or []),
                "dirty": bool(self._dirty),
                "clean_exit": bool(clean_exit),
                "pending_restore": bool(pending_restore),
                "updated_at": time.time(),
            }
            _write_json_atomic(_recovery_file_path(), payload)
        except Exception:
            pass

    def _autosave_session(self) -> None:
        try:
            steps = self.project.get("steps") or []
            if steps or os.path.exists(self.autosave_path):
                _write_json_atomic(self.autosave_path, self.project)
            self._mark_recovery_state(clean_exit=False)
        except Exception:
            pass

    def _on_project_mutated(self) -> None:
        self._dirty = True
        self._autosave_session()

    def _apply_loaded_project(self, loaded: dict, source_label: str = "") -> None:
        loaded.setdefault("meta", {})
        self.project = loaded
        for k, var in self.meta_vars.items():
            var.set(self.project.get("meta", {}).get(k, ""))
        self.theme_var.set(self.project.get("meta", {}).get("theme", "grey"))
        self.meta_obj_text.delete("1.0", tk.END)
        self.meta_obj_text.insert("1.0", self.project.get("meta", {}).get("objective", ""))
        self.selected_idx = None
        self._refresh_steps_list()
        if self.project["steps"]:
            self._select_step(0)
        else:
            self.canvas_pane.clear()
        if source_label:
            self.status_var.set(source_label)

    def _check_crash_recovery(self) -> None:
        self._recovery_after_id = None
        if self._closing or self.project["steps"] or self.listener.recording:
            return
        rec = self._previous_recovery or {}
        if not isinstance(rec, dict):
            return
        autosave_path = str(rec.get("autosave_path") or "").strip()
        if not autosave_path or autosave_path == self.autosave_path or not os.path.isfile(autosave_path):
            return
        was_unclean = not bool(rec.get("clean_exit", True))
        pending_restore = bool(rec.get("pending_restore", False))
        if not was_unclean and not pending_restore:
            return
        try:
            with open(autosave_path, "r", encoding="utf-8") as fh:
                recovered = json.load(fh)
            steps = recovered.get("steps") if isinstance(recovered, dict) else None
            if not isinstance(steps, list) or not steps:
                return
        except Exception:
            return

        if pending_restore:
            self._apply_loaded_project(
                recovered,
                source_label=f"Restored {len(steps)} step(s) after update restart.",
            )
            self._dirty = bool(rec.get("dirty", True))
            self._autosave_session()
            return

        if messagebox.askyesno(
            "Recover Unsaved Session",
            f"The previous StepGuide Studio session ended unexpectedly with {len(steps)} step(s) "
            f"autosaved on disk.\n\nRestore those {len(steps)} step(s) into the editor now?",
            parent=self.root,
        ):
            self._apply_loaded_project(
                recovered,
                source_label=f"Recovered {len(steps)} step(s) from previous session.",
            )
            self._dirty = True
            self._autosave_session()

    # ------------------------------------------------------------------ Step Management
    def _get_selected_step(self) -> Optional[dict]:
        if self.selected_idx is None or not (0 <= self.selected_idx < len(self.project["steps"])):
            return None
        return self.project["steps"][self.selected_idx]

    def _refresh_steps_list(self) -> None:
        self.steps_listbox.delete(0, tk.END)
        for i, step in enumerate(self.project["steps"], start=1):
            self.steps_listbox.insert(tk.END, f"{i}. {step.get('title') or f'Step {i}'}")
        if self.selected_idx is not None and 0 <= self.selected_idx < len(self.project["steps"]):
            self.steps_listbox.selection_clear(0, tk.END)
            self.steps_listbox.selection_set(self.selected_idx)
            self.steps_listbox.see(self.selected_idx)

    def _on_step_selected(self, _event=None) -> None:
        sel = self.steps_listbox.curselection()
        if sel:
            self._select_step(sel[0])

    def _select_step(self, idx: int) -> None:
        if idx < 0 or idx >= len(self.project["steps"]):
            return
        self.selected_idx = idx
        step = self.project["steps"][idx]

        self._suppress_text_sync = True
        self.step_title_var.set(step.get("title", ""))
        self.step_nav_var.set(step.get("menu_path", ""))
        self.step_desc_text.delete("1.0", tk.END)
        self.step_desc_text.insert("1.0", step.get("description", ""))
        self.step_note_text.delete("1.0", tk.END)
        self.step_note_text.insert("1.0", step.get("note", ""))
        self._suppress_text_sync = False

        self.steps_listbox.selection_clear(0, tk.END)
        self.steps_listbox.selection_set(idx)
        self.canvas_pane.reset_zoom(render=False)
        self.canvas_pane.render()

    def _save_current_step_fields(self) -> None:
        if self._suppress_text_sync or self.selected_idx is None:
            return
        if not (0 <= self.selected_idx < len(self.project["steps"])):
            return
        step = self.project["steps"][self.selected_idx]
        new_title = self.step_title_var.get()
        step["title"] = new_title
        step["menu_path"] = self.step_nav_var.get()
        step["description"] = self.step_desc_text.get("1.0", "end-1c")
        step["note"] = self.step_note_text.get("1.0", "end-1c")
        self.steps_listbox.delete(self.selected_idx)
        self.steps_listbox.insert(self.selected_idx, f"{self.selected_idx + 1}. {new_title or f'Step {self.selected_idx + 1}'}")
        self.steps_listbox.selection_set(self.selected_idx)
        self._on_project_mutated()

    def _insert_arrow_symbol(self) -> None:
        cur = self.step_nav_var.get()
        sep = " ➡ " if cur and not cur.endswith(" ") else "➡ "
        self.step_nav_var.set(cur + sep)
        self.step_nav_entry.focus_set()
        self.step_nav_entry.icursor(tk.END)

    def move_step(self, delta: int) -> None:
        if self.selected_idx is None:
            return
        new_idx = self.selected_idx + delta
        steps = self.project["steps"]
        if not (0 <= new_idx < len(steps)):
            return
        steps[self.selected_idx], steps[new_idx] = steps[new_idx], steps[self.selected_idx]
        self.selected_idx = new_idx
        self._refresh_steps_list()
        self._select_step(new_idx)
        self._on_project_mutated()

    def delete_step(self) -> None:
        if self.selected_idx is None:
            return
        steps = self.project["steps"]
        if not (0 <= self.selected_idx < len(steps)):
            return
        steps.pop(self.selected_idx)
        if not steps:
            self.selected_idx = None
            self.canvas_pane.clear()
            self._refresh_steps_list()
            self._on_project_mutated()
            return
        new_idx = min(self.selected_idx, len(steps) - 1)
        self._refresh_steps_list()
        self._select_step(new_idx)
        self._on_project_mutated()

    def _sync_meta(self, key: str) -> None:
        self.project["meta"][key] = self.meta_vars[key].get()
        self._on_project_mutated()

    def _sync_objective(self) -> None:
        self.project["meta"]["objective"] = self.meta_obj_text.get("1.0", "end-1c")
        self._on_project_mutated()

    # ------------------------------------------------------------------ Save / Load / Export
    def _safe_guide_filename(self) -> str:
        default_name = (self.project["meta"].get("title") or "Untitled_Guide").strip()
        return "".join(c if c.isalnum() or c in " -_" else "_" for c in default_name).strip() or "Untitled_Guide"

    def save_current_step_as(self, out_path: Optional[str] = None) -> Optional[str]:
        step = self._get_selected_step()
        if step is None or self.selected_idx is None:
            messagebox.showwarning("No Step Selected", "Please select a step first before saving it.")
            return None
        interactive = out_path is None
        try:
            if out_path is not None:
                saved = _export_single_step_to_path(
                    step,
                    self.selected_idx + 1,
                    out_path,
                    project_meta=self.project.get("meta", {}),
                )
            else:
                saved = _save_step_as_dialog(
                    step,
                    self.selected_idx + 1,
                    parent=self.root,
                    project_meta=self.project.get("meta", {}),
                )
            if saved:
                verified = _verify_saved_files([saved])[0]
                self._last_export_dir = os.path.dirname(verified)
                self.status_var.set(f"Saved step: {verified}")
                if interactive:
                    if messagebox.askyesno("Step Saved", f"Saved step to:\n\n{verified}\n\nOpen it now?", parent=self.root):
                        _open_file_cross_platform(verified)
                return verified
            return saved
        except Exception as exc:
            messagebox.showerror("Save Step Error", f"Failed to save step:\n{exc}", parent=self.root)
            return None

    def save_current_image_as(self) -> Optional[str]:
        return self.save_current_step_as()

    def open_video_editor(self) -> Optional[VideoEditorDialog]:
        """Open the Screen-Studio-style Video Speed, Smooth Zoom & Annotation Editor."""
        has_frames = bool(self.video_meta and self.video_meta.get("frames"))
        if not self.project["steps"] and not has_frames:
            messagebox.showinfo(
                "No Content",
                "Record a workflow or import screenshots before opening the Video Editor.",
                parent=self.root,
            )
            return None

        if self.video_editor_dialog is not None:
            try:
                if self.video_editor_dialog.winfo_exists():
                    self.video_editor_dialog.lift()
                    self.video_editor_dialog.focus_force()
                    return self.video_editor_dialog
            except tk.TclError:
                pass

        def _on_segments_changed(segs: list[dict]) -> None:
            self.video_segments = [dict(s) for s in segs]

        dlg = VideoEditorDialog(
            parent=self.root,
            project=self.project,
            video_meta=self.video_meta,
            segments=self.video_segments,
            on_segments_changed=_on_segments_changed,
            icon_photo=self._app_icon_photo,
        )
        self.video_editor_dialog = dlg
        self._bind_bounds_tracking(dlg)
        dlg.update_idletasks()
        self._refresh_excluded_bounds()
        return dlg

    def _prompt_video_after_save(self, saved_paths: Optional[list[str]] = None) -> None:
        if saved_paths:
            listed = "\n".join(f"• {p}" for p in saved_paths)
            msg = (
                f"Saved successfully to:\n\n{listed}\n\n"
                "Would you like to customize speed/zoom/annotations and save a walkthrough video (.mp4)?"
            )
        else:
            msg = "Document saved! Would you like to customize speed/zoom/annotations and save a walkthrough video (.mp4)?"
        if messagebox.askyesno("Document Saved — Create Walkthrough Video?", msg, parent=self.root):
            self.open_video_editor()

    def save_word(self, out_docx: Optional[str] = None) -> Optional[str]:
        if not self.project["steps"]:
            messagebox.showwarning("No Steps", "Please record or import at least one step before saving.")
            return None
        interactive = out_docx is None
        if out_docx is None:
            out_docx = filedialog.asksaveasfilename(
                title="Save Guide as Word Document (.docx)",
                initialdir=self._last_export_dir,
                initialfile=f"{self._safe_guide_filename()}.docx",
                defaultextension=".docx",
                filetypes=[("Word Document", "*.docx")],
            )
            if not out_docx:
                return None
        out_docx = _ensure_extension(out_docx, ".docx")

        try:
            if self.studio_block_anim is not None:
                self.studio_block_anim.start("busy")
            self.status_var.set("Generating Word document (.docx)...")
            self.root.update_idletasks()
            export_docx(self.project, out_docx, progress_cb=lambda m: self.status_var.set(m))
            verified = _verify_saved_files([out_docx])[0]
            self._last_export_dir = os.path.dirname(verified)
            self.status_var.set(f"Saved Word document: {verified}")
            if self.studio_block_anim is not None:
                self.studio_block_anim.stop()
            if interactive:
                self._prompt_video_after_save([verified])
            return verified
        except Exception as exc:
            if self.studio_block_anim is not None:
                self.studio_block_anim.stop()
            messagebox.showerror("Save Error", f"Failed to save Word document:\n{exc}")
            self.status_var.set("Word save failed.")
            return None

    def save_pdf(self, out_pdf: Optional[str] = None) -> Optional[str]:
        if not self.project["steps"]:
            messagebox.showwarning("No Steps", "Please record or import at least one step before saving.")
            return None
        interactive = out_pdf is None
        if out_pdf is None:
            out_pdf = filedialog.asksaveasfilename(
                title="Save Guide as PDF (.pdf)",
                initialdir=self._last_export_dir,
                initialfile=f"{self._safe_guide_filename()}.pdf",
                defaultextension=".pdf",
                filetypes=[("PDF Document", "*.pdf")],
            )
            if not out_pdf:
                return None
        out_pdf = _ensure_extension(out_pdf, ".pdf")

        try:
            if self.studio_block_anim is not None:
                self.studio_block_anim.start("busy")
            self.status_var.set("Generating PDF document (.pdf)...")
            self.root.update_idletasks()
            export_pdf(self.project, out_pdf, progress_cb=lambda m: self.status_var.set(m))
            verified = _verify_saved_files([out_pdf])[0]
            self._last_export_dir = os.path.dirname(verified)
            self.status_var.set(f"Saved PDF document: {verified}")
            if self.studio_block_anim is not None:
                self.studio_block_anim.stop()
            if interactive:
                self._prompt_video_after_save([verified])
            return verified
        except Exception as exc:
            if self.studio_block_anim is not None:
                self.studio_block_anim.stop()
            messagebox.showerror("Save Error", f"Failed to save PDF:\n{exc}")
            self.status_var.set("PDF save failed.")
            return None

    def save_project(self) -> None:
        path = filedialog.asksaveasfilename(
            initialdir=PROJECTS_ROOT,
            defaultextension=".json",
            filetypes=[("StepGuide Project", "*.json")],
        )
        if not path:
            return
        path = _ensure_extension(path, ".json")
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(self.project, f, indent=2)
            verified = _verify_saved_files([path])[0]
            self._saved_project_path = verified
            self._dirty = False
            self._mark_recovery_state(clean_exit=False)
            self.status_var.set(f"Project saved: {verified}")
            messagebox.showinfo("Project Saved", f"Project saved to:\n\n{verified}", parent=self.root)
        except Exception as exc:
            messagebox.showerror("Save Project Error", f"Failed to save project:\n{exc}", parent=self.root)

    def load_project(self) -> None:
        path = filedialog.askopenfilename(
            initialdir=PROJECTS_ROOT,
            filetypes=[("StepGuide Project", "*.json")],
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if not isinstance(loaded, dict) or not isinstance(loaded.get("steps"), list):
                raise ValueError("Invalid StepGuide project file (missing 'steps' list).")
        except Exception as exc:
            messagebox.showerror("Load Project Error", f"Failed to load project:\n{exc}", parent=self.root)
            return
        self._saved_project_path = os.path.abspath(path)
        self._dirty = False
        self._apply_loaded_project(loaded, source_label=f"Loaded project: {path}")
        self._autosave_session()

    def export_all(self) -> None:
        if not self.project["steps"]:
            messagebox.showwarning("No Steps", "Please record or import at least one step before exporting.")
            return

        out_pdf = filedialog.asksaveasfilename(
            title="Choose Output PDF Name (DOCX, PPTX, MD & HTML saved alongside it)",
            initialdir=self._last_export_dir,
            initialfile=f"{self._safe_guide_filename()}.pdf",
            defaultextension=".pdf",
            filetypes=[("PDF Document", "*.pdf")],
        )
        if not out_pdf:
            return
        out_pdf = _ensure_extension(out_pdf, ".pdf")

        base = os.path.splitext(out_pdf)[0]
        out_docx = f"{base}.docx"
        out_pptx = f"{base}.pptx"
        out_md = f"{base}.md"
        out_html = f"{base}.html"

        try:
            if self.studio_block_anim is not None:
                self.studio_block_anim.start("busy")
            self.status_var.set("Generating DOCX...")
            self.root.update_idletasks()
            export_docx(self.project, out_docx, progress_cb=lambda m: self.status_var.set(m))

            self.status_var.set("Generating PDF...")
            self.root.update_idletasks()
            export_pdf(self.project, out_pdf, docx_path=out_docx)

            self.status_var.set("Generating PowerPoint (PPTX)...")
            self.root.update_idletasks()
            export_pptx(self.project, out_pptx)

            self.status_var.set("Generating Markdown & HTML...")
            self.root.update_idletasks()
            export_markdown(self.project, out_md)
            export_html(self.project, out_html)

            verified = _verify_saved_files([out_pdf, out_docx, out_pptx, out_md, out_html])
            self._last_export_dir = os.path.dirname(verified[0])
            if self.studio_block_anim is not None:
                self.studio_block_anim.stop()
            self.status_var.set(f"Exported to {self._last_export_dir}: .pdf, .docx, .pptx, .md, .html")
            self._prompt_video_after_save(verified)
        except Exception as exc:
            if self.studio_block_anim is not None:
                self.studio_block_anim.stop()
            messagebox.showerror("Export Error", f"Failed to export guide:\n{exc}")
            self.status_var.set("Export failed.")

    # ------------------------------------------------------------------ Auto-Updater
    def _post_ui(self, fn: Callable[..., None], *args) -> None:
        if self._closing:
            return
        self._ui_queue.put((fn, args))

    def _drain_ui_queue(self) -> None:
        if self._closing:
            return
        while True:
            try:
                fn, args = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                if not self._closing:
                    fn(*args)
            except Exception:
                pass
        if self.listener.recording or self.quick_dialog is not None:
            self._refresh_excluded_bounds()
        if not self._closing:
            try:
                self._ui_drain_after_id = self.root.after(25, self._drain_ui_queue)
            except (tk.TclError, RuntimeError):
                self._ui_drain_after_id = None

    def _toggle_auto_update(self) -> None:
        self._settings["auto_update"] = bool(self.auto_update_var.get())
        _save_user_settings(self._settings)
        state = "ON" if self._settings["auto_update"] else "OFF"
        self.status_var.set(f"Auto-update on launch: {state}")

    def _schedule_startup_update_check(self) -> None:
        if self._closing or not self.auto_update_var.get() or self._update_in_progress:
            return
        self._start_update_thread(manual=False)

    def check_updates_now(self) -> None:
        if self._update_in_progress:
            self.status_var.set("Update check already in progress...")
            return
        self.status_var.set("Checking for updates...")
        self._start_update_thread(manual=True)

    def _start_update_thread(self, manual: bool) -> None:
        self._update_in_progress = True
        thread = threading.Thread(target=self._update_worker, kwargs={"manual": manual}, daemon=True)
        thread.start()

    def _has_active_work(self) -> bool:
        return bool(
            self.listener.recording
            or self._quick_dialog_open
            or len(self.project.get("steps") or []) > 0
        )

    def _update_worker(self, manual: bool) -> None:
        try:
            update_info = check_for_updates(timeout=5.0)
            if self._closing:
                return
            if not update_info:
                if manual:
                    self._post_ui(self._notify_up_to_date)
                return

            ver = update_info.get("version", "latest")
            if not manual and not self._settings.get("auto_update", True):
                return
            if not manual and self._has_active_work():
                self._post_ui(
                    self.status_var.set,
                    f"Update {ver} available — save your project and click '↻ Check Updates' to install.",
                )
                return

            self._post_ui(self.status_var.set, f"Update {ver} found. Downloading...")
            ok, msg = download_and_apply_update(
                update_info,
                progress_cb=lambda m: self._post_ui(self.status_var.set, m),
                auto_relaunch=True,
                on_exit=lambda: self._post_ui(self._exit_for_update),
                should_abort=(lambda: self._closing or self._has_active_work()) if not manual else None,
            )
            if self._closing:
                return
            if not ok:
                self._post_ui(self._notify_update_result, ok, msg, manual)
            elif not is_frozen():
                self._post_ui(self._notify_source_update_ready, ver, msg, manual)
        finally:
            self._update_in_progress = False

    def _notify_up_to_date(self) -> None:
        self.status_var.set(f"{APP_NAME} v{__version__} is up to date.")
        messagebox.showinfo("Up to Date", f"You are running the latest version (v{__version__}).", parent=self.root)

    def _notify_update_result(self, ok: bool, msg: str, manual: bool) -> None:
        self.status_var.set(msg)
        if manual and not ok:
            messagebox.showwarning("Update Check", msg, parent=self.root)

    def _notify_source_update_ready(self, ver: str, msg: str, manual: bool) -> None:
        self.status_var.set(msg)
        if manual or not self.project["steps"]:
            if messagebox.askyesno(
                "Update Ready",
                f"Updated to {ver} from GitHub.\n\nRestart {APP_NAME} now?",
                parent=self.root,
            ):
                self._relaunch_source_app()

    def _exit_for_update(self) -> None:
        if self.project.get("steps"):
            try:
                _write_json_atomic(self.autosave_path, self.project)
            except Exception:
                pass
            self._mark_recovery_state(clean_exit=True, pending_restore=True)
        self._on_close(preserve_pending_restore=bool(self.project.get("steps")))

    def _relaunch_source_app(self) -> None:
        self._closing = True
        self.listener.stop()
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        os.execv(sys.executable, [sys.executable] + sys.argv)

    def _on_close(self, preserve_pending_restore: bool = False) -> None:
        self._closing = True
        self._quick_dialog_open = False
        self._refresh_excluded_bounds()
        if not preserve_pending_restore:
            try:
                if self.project.get("steps"):
                    _write_json_atomic(self.autosave_path, self.project)
            except Exception:
                pass
            self._mark_recovery_state(clean_exit=True, pending_restore=False)
        for attr in ("_ui_drain_after_id", "_recovery_after_id", "_startup_update_after_id"):
            after_id = getattr(self, attr, None)
            if after_id is not None:
                try:
                    self.root.after_cancel(after_id)
                except (tk.TclError, RuntimeError):
                    pass
                setattr(self, attr, None)
        if self.video_recorder is not None:
            try:
                self.video_recorder.stop()
            except Exception:
                pass
            self.video_recorder = None
        if self.studio_block_anim is not None:
            self.studio_block_anim.stop()
        if self.mini_block_anim is not None:
            self.mini_block_anim.stop()
        self.listener.stop()
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def main() -> None:
    _enable_linux_x11_threads()
    # className sets WM_CLASS on Linux so the .desktop entry (StartupWMClass) matches.
    root = tk.Tk(className="StepGuideStudio")
    install_linux_desktop_icons()
    StepGuideApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
