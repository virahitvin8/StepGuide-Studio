"""StepGuide Studio — Universal Desktop Step-by-Step Annotated Guide & SOP Builder."""

from __future__ import annotations

import json
import os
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

from capture import GlobalStepListener, render_annotated_image
from exporter import export_docx, export_html, export_markdown, export_pdf, export_pptx
from platform_hooks import get_active_window_info, list_open_windows
from updater import check_for_updates, download_and_apply_update, is_frozen
from version import __version__


APP_NAME = "StepGuide Studio"

if getattr(sys, "frozen", False):
    BUNDLE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
    _exec_dir = os.path.dirname(os.path.abspath(sys.executable))
    WORK_ROOT = _exec_dir if os.access(_exec_dir, os.W_OK) else os.path.join(os.path.expanduser("~"), "StepGuideStudio")
else:
    BUNDLE_DIR = os.path.dirname(os.path.abspath(__file__))
    WORK_ROOT = BUNDLE_DIR

ASSETS_DIR = os.path.join(BUNDLE_DIR, "assets")
PROJECTS_ROOT = os.path.join(WORK_ROOT, "projects")
EXPORTS_ROOT = os.path.join(WORK_ROOT, "exports")

UI_FONT = "Segoe UI" if sys.platform.startswith("win") else ("Helvetica Neue" if sys.platform == "darwin" else "DejaVu Sans")

ANNOTATION_TOOLS = [
    ("#📦 Numbered Box", "numbered_box"),
    ("📦 Box", "box"),
    ("↗ Arrow", "arrow"),
    ("① Number", "badge"),
    ("💬 Callout", "callout"),
    ("🎯 Click", "click"),
    ("🕶 Blur", "blur"),
    ("✂ Crop", "crop"),
]

COLOR_SWATCHES = [
    ("Red", "#E53935"),
    ("Orange", "#FF5722"),
    ("Blue", "#1D4ED8"),
    ("Green", "#16A34A"),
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


def _apply_window_icon(win: tk.Misc, icon_photo: Optional[ImageTk.PhotoImage]) -> None:
    """Apply the StepGuide Studio icon cross-platform (iconphoto + Windows .ico)."""
    if icon_photo is not None:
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

        self._canvas_scale = 1.0
        self._crop_ox = 0
        self._crop_oy = 0
        self._tk_photo: Optional[ImageTk.PhotoImage] = None
        self._drag_start: Optional[tuple[int, int]] = None
        self._drag_preview_id: Optional[int] = None

        self._build_toolbar(compact=compact)

        self.canvas = tk.Canvas(self, bg="#334155", highlightthickness=0, cursor="crosshair")
        self.canvas.pack(fill="both", expand=True, padx=8, pady=8)
        self.canvas.bind("<Configure>", lambda _e: self.render())
        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)

    def _build_toolbar(self, compact: bool) -> None:
        bar = tk.Frame(self, bg="#F1F5F9", padx=6, pady=5)
        bar.pack(fill="x")

        if compact:
            row1 = tk.Frame(bar, bg="#F1F5F9")
            row1.pack(fill="x", pady=(0, 3))
            row2 = tk.Frame(bar, bg="#F1F5F9")
            row2.pack(fill="x")
            tool_parent = row1
            ctrl_parent = row2
        else:
            tool_parent = bar
            ctrl_parent = bar

        for label, val in ANNOTATION_TOOLS:
            tk.Radiobutton(
                tool_parent,
                text=label,
                variable=self.current_tool,
                value=val,
                indicatoron=False,
                bg="#FFFFFF",
                selectcolor="#FEE2E2",
                fg="#0F172A",
                font=(UI_FONT, 8 if compact else 9, "bold"),
                padx=5 if compact else 7,
                pady=3 if compact else 4,
                relief="groove",
                cursor="hand2",
            ).pack(side="left", padx=2)

        for idx, (_cname, chex) in enumerate(COLOR_SWATCHES):
            tk.Radiobutton(
                ctrl_parent,
                text="",
                variable=self.current_color,
                value=chex,
                indicatoron=False,
                bg=chex,
                selectcolor=chex,
                width=2,
                relief="raised",
                cursor="hand2",
            ).pack(side="left", padx=(6 if (idx == 0 and not compact) else 2, 0))

        ttk.Button(ctrl_parent, text="↩ Undo", command=self.undo_annotation).pack(side="right", padx=2)
        ttk.Button(ctrl_parent, text="Reset Crop", command=self.reset_crop).pack(side="right", padx=2)

    def clear(self) -> None:
        self._tk_photo = None
        self.canvas.delete("all")

    def render(self) -> None:
        self.canvas.delete("all")
        step = self._step_getter()
        if not step:
            return
        raw_path = step.get("raw_path", "")
        if not raw_path or not os.path.exists(raw_path):
            return

        crop = step.get("crop")
        if crop and len(crop) == 4:
            self._crop_ox = min(int(crop[0]), int(crop[2]))
            self._crop_oy = min(int(crop[1]), int(crop[3]))
        else:
            self._crop_ox, self._crop_oy = 0, 0

        rendered = render_annotated_image(raw_path, step.get("annotations", []), crop=crop)
        cw = max(120, self.canvas.winfo_width() - 16)
        ch = max(120, self.canvas.winfo_height() - 16)
        scale = min(cw / rendered.width, ch / rendered.height, 1.0)
        self._canvas_scale = scale
        disp_w = max(1, int(rendered.width * scale))
        disp_h = max(1, int(rendered.height * scale))

        disp_img = rendered.resize((disp_w, disp_h), Image.Resampling.LANCZOS)
        self._tk_photo = ImageTk.PhotoImage(disp_img)
        self.canvas.create_image(0, 0, anchor="nw", image=self._tk_photo)

    def _canvas_to_raw(self, cx: int, cy: int) -> tuple[int, int]:
        rx = int(cx / self._canvas_scale) + self._crop_ox
        ry = int(cy / self._canvas_scale) + self._crop_oy
        return rx, ry

    def _on_press(self, event) -> None:
        if self._step_getter() is None:
            return
        self._drag_start = (event.x, event.y)

    def _on_drag(self, event) -> None:
        if self._drag_start is None:
            return
        if self._drag_preview_id is not None:
            self.canvas.delete(self._drag_preview_id)
            self._drag_preview_id = None

        tool = self.current_tool.get()
        x0, y0 = self._drag_start
        color = self.current_color.get() if tool != "blur" else "#64748B"
        if tool in ("numbered_box", "box", "blur", "crop"):
            dash = (4, 4) if tool == "crop" else None
            self._drag_preview_id = self.canvas.create_rectangle(
                x0,
                y0,
                event.x,
                event.y,
                outline="#FFFFFF" if tool == "crop" else color,
                width=3,
                dash=dash,
            )
        elif tool == "arrow":
            self._drag_preview_id = self.canvas.create_line(
                x0, y0, event.x, event.y, fill=color, width=3, arrow=tk.LAST
            )

    def _on_release(self, event) -> None:
        step = self._step_getter()
        if self._drag_start is None or step is None:
            return
        if self._drag_preview_id is not None:
            self.canvas.delete(self._drag_preview_id)
            self._drag_preview_id = None

        x0, y0 = self._drag_start
        self._drag_start = None
        rx1, ry1 = self._canvas_to_raw(x0, y0)
        rx2, ry2 = self._canvas_to_raw(event.x, event.y)
        self.apply_tool_gesture(rx1, ry1, rx2, ry2)

    def apply_tool_gesture(self, rx1: int, ry1: int, rx2: int, ry2: int, callout_text: Optional[str] = None) -> None:
        """Apply the currently active annotation tool in raw image coordinates."""
        step = self._step_getter()
        if step is None:
            return
        tool = self.current_tool.get()
        color = self.current_color.get()
        anns = step.setdefault("annotations", [])

        if tool == "numbered_box" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            next_num = sum(1 for a in anns if a.get("label")) + 1
            anns.append(
                {"type": "box", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2, "color": color, "width": 4, "label": str(next_num)}
            )
        elif tool == "box" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append({"type": "box", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2, "color": color, "width": 4})
        elif tool == "arrow" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append({"type": "arrow", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2, "color": color, "width": 4})
        elif tool == "blur" and (abs(rx2 - rx1) > 8 or abs(ry2 - ry1) > 8):
            anns.append({"type": "blur", "x1": rx1, "y1": ry1, "x2": rx2, "y2": ry2})
        elif tool == "crop" and abs(rx2 - rx1) > 25 and abs(ry2 - ry1) > 25:
            step["crop"] = [rx1, ry1, rx2, ry2]
        elif tool == "badge":
            next_num = sum(1 for a in anns if a.get("label")) + 1
            anns.append({"type": "badge", "x": rx2, "y": ry2, "label": str(next_num), "color": color})
        elif tool == "callout":
            text = callout_text
            if text is None:
                text = simpledialog.askstring("Callout Text", "Enter callout label:", parent=self._dialog_parent)
            if text and text.strip():
                anns.append({"type": "callout", "x": rx2, "y": ry2, "text": text.strip(), "color": color})
        elif tool == "click":
            anns.append({"type": "click", "x": rx2, "y": ry2, "label": str(self._step_number_getter()), "color": color})

        self.render()
        if self._on_change:
            self._on_change()

    def undo_annotation(self) -> None:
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
        self.geometry("1080x720")
        self.minsize(880, 580)
        self.configure(bg="#F8FAFC")
        _apply_window_icon(self, icon_photo)

        # Center on screen and keep topmost even when main studio is hidden
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        px = max(20, (sw - 1080) // 2)
        py = max(20, (sh - 720) // 2)
        self.geometry(f"1080x720+{px}+{py}")
        self.attributes("-topmost", True)

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self.discard)
        self.bind("<Escape>", lambda _e: self.discard())

        self.lift()
        try:
            self.focus_force()
            self.grab_set()
        except tk.TclError:
            pass
        self.after(60, self.canvas_pane.render)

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
        if out_path is not None:
            return _export_single_step_to_path(self.step, self.step_number, out_path, project_meta=self._project_meta)
        return _save_step_as_dialog(self.step, self.step_number, parent=self, project_meta=self._project_meta)

    def save_image_as(self) -> Optional[str]:
        return self.save_step_as()

    def keep(self) -> None:
        if self._resolved:
            return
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

        os.makedirs(PROJECTS_ROOT, exist_ok=True)
        os.makedirs(EXPORTS_ROOT, exist_ok=True)

        self._app_icon_photo: Optional[ImageTk.PhotoImage] = None
        self._topbar_logo_photo: Optional[ImageTk.PhotoImage] = None
        self._load_brand_icons()
        _apply_window_icon(self.root, self._app_icon_photo)

        self.session_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.raw_dir = os.path.join(PROJECTS_ROOT, f"session_{self.session_id}", "raw")
        os.makedirs(self.raw_dir, exist_ok=True)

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
        self.annotate_imm_var = tk.BooleanVar(value=True)
        self.auto_update_var = tk.BooleanVar(value=bool(self._settings.get("auto_update", True)))
        self.theme_var = tk.StringVar(value="grey")
        self._suppress_text_sync = False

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

        self._build_ui()

        self.listener = GlobalStepListener(
            on_capture=self._on_background_capture,
            is_excluded_point=self._is_point_inside_recorder,
            on_toggle_pause=lambda: self.root.after(0, self.toggle_pause),
        )
        self.listener.capture_on_click = self.auto_click_var.get()
        self.listener.locked_window = None
        self.listener.start()
        self._refresh_window_list()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(1500, self._schedule_startup_update_check)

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
            font=(UI_FONT, 13, "bold"),
        ).pack(side="left", padx=(0, 14))

        self.rec_btn = tk.Button(
            topbar,
            text="● Start Recording",
            bg="#DC2626",
            fg="#FFFFFF",
            activebackground="#B91C1C",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 10, "bold"),
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2",
            command=self.start_recording,
        )
        self.rec_btn.pack(side="left", padx=4)

        tk.Button(
            topbar,
            text="📸 Clean Snap (3s)",
            bg="#334155",
            fg="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
            relief="flat",
            padx=9,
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
            padx=9,
            pady=5,
            cursor="hand2",
            command=self.import_screenshots,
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
            padx=10,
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
            padx=10,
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
            padx=9,
            pady=5,
            cursor="hand2",
            command=self.export_all,
        ).pack(side="right", padx=3)

        # --- Recording Controls & Window Lock Strip ---
        ctrl_bar = tk.Frame(self.root, bg="#0F172A", padx=12, pady=6)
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
            font=(UI_FONT, 9, "bold"),
            command=self._sync_auto_click,
        ).pack(side="left", padx=(0, 10))

        tk.Checkbutton(
            ctrl_bar,
            text="Annotate Immediately on Capture",
            variable=self.annotate_imm_var,
            bg="#0F172A",
            fg="#E2E8F0",
            selectcolor="#1E293B",
            activebackground="#0F172A",
            activeforeground="#FFFFFF",
            font=(UI_FONT, 9, "bold"),
        ).pack(side="left", padx=(0, 14))

        tk.Label(
            ctrl_bar,
            text="Lock to Window:",
            bg="#0F172A",
            fg="#CBD5E1",
            font=(UI_FONT, 9, "bold"),
        ).pack(side="left", padx=(0, 6))

        self._studio_lock_combo = ttk.Combobox(
            ctrl_bar,
            textvariable=self.lock_display_var,
            state="readonly",
            width=26,
            postcommand=self._refresh_window_list,
        )
        self._studio_lock_combo.pack(side="left", padx=(0, 4))
        self._studio_lock_combo.bind("<<ComboboxSelected>>", self._on_window_selected)

        ttk.Button(ctrl_bar, text="↻", width=3, command=self._refresh_window_list).pack(side="left", padx=2)
        ttk.Button(
            ctrl_bar,
            textvariable=self.lock_btn_text_var,
            command=self.toggle_lock_current,
        ).pack(side="left", padx=4)

        tk.Button(
            ctrl_bar,
            text="Open Project",
            bg="#334155",
            fg="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            relief="flat",
            padx=9,
            pady=3,
            cursor="hand2",
            command=self.load_project,
        ).pack(side="right", padx=3)

        tk.Button(
            ctrl_bar,
            text="Save Project",
            bg="#334155",
            fg="#FFFFFF",
            font=(UI_FONT, 8, "bold"),
            relief="flat",
            padx=9,
            pady=3,
            cursor="hand2",
            command=self.save_project,
        ).pack(side="right", padx=3)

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

        # Bottom Status Bar + Update Controls
        status_bar = tk.Frame(self.root, bg="#0F172A")
        status_bar.pack(fill="x", side="bottom")

        self.status_var = tk.StringVar(value="Ready.")
        tk.Label(
            status_bar,
            textvariable=self.status_var,
            bg="#0F172A",
            fg="#E2E8F0",
            anchor="w",
            padx=12,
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
        win_id = (win.get("win_id") or "").strip().lower()
        if win_id:
            for w in (self.root, self.mini_win, self.quick_dialog):
                if w is None:
                    continue
                try:
                    if win_id == hex(w.winfo_id()).lower() or win_id == str(w.winfo_id()):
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

    def _is_point_inside_recorder(self, x: int, y: int) -> bool:
        """Prevent clicks on StepGuide Studio, Mini Bar, or QuickAnnotateDialog from being recorded."""
        for win in (self.root, self.mini_win, self.quick_dialog):
            if win is None:
                continue
            try:
                if win.state() not in ("normal", "zoomed") or not win.winfo_viewable():
                    continue
                wx, wy = win.winfo_rootx(), win.winfo_rooty()
                ww, wh = win.winfo_width(), win.winfo_height()
                if wx <= x <= wx + ww and wy <= y <= wy + wh:
                    return True
            except tk.TclError:
                continue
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
        self.root.withdraw()
        self._show_mini_bar()

    def stop_recording(self) -> None:
        """Stop capturing and return to the full Studio Editor."""
        self.listener.recording = False
        self.listener.paused = False
        if self.mini_win is not None:
            try:
                self.mini_win.destroy()
            except tk.TclError:
                pass
            self.mini_win = None
            self._mini_lock_combo = None
        self.root.deiconify()
        self.root.lift()
        self._refresh_steps_list()
        if self.project["steps"] and self.selected_idx is None:
            self._select_step(0)
        self.status_var.set(f"Recording stopped. {len(self.project['steps'])} steps ready to annotate and export.")

    def toggle_pause(self) -> None:
        if not self.listener.recording:
            return
        self.listener.paused = not self.listener.paused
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
        ).pack(side="left", padx=(0, 8))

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
        ).pack(side="left", padx=(0, 10))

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

    def manual_clean_snap_with_hide(self) -> None:
        """Hide Studio, wait 3s so user can open a menu, and take a clean full-screen shot."""
        self.root.withdraw()
        self.root.after(3000, self._finish_delayed_snap)

    def _finish_delayed_snap(self) -> None:
        self.listener.capture_clean_fullscreen()
        self.root.deiconify()
        self.root.lift()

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
        self.status_var.set(f"Imported {len(paths)} screenshot(s). Crop and add red arrows / numbered boxes!")

    def _on_background_capture(self, img: Image.Image, ann: Optional[dict], win_info: dict[str, str]) -> None:
        """Called from pynput listener thread; saves raw image and dispatches to UI thread."""
        if self.quick_dialog is not None:
            return
        ts = int(time.time() * 1000)
        raw_path = os.path.join(self.raw_dir, f"raw_{ts}.png")
        img.save(raw_path, format="PNG")
        self.root.after(0, self._handle_captured_step, raw_path, ann, win_info)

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
        return dlg

    def _on_quick_keep(self, step: dict) -> None:
        self.quick_dialog = None
        self.listener.paused = self._pre_dialog_paused
        if self.mini_pause_btn:
            self.mini_pause_btn.config(text="▶ Resume (F10)" if self.listener.paused else "⏸ Pause (F10)")
        self._commit_step(step)

    def _on_quick_discard(self, step: dict) -> None:
        self.quick_dialog = None
        self.listener.paused = self._pre_dialog_paused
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
        self._update_mini_status()
        self._refresh_steps_list()
        self._select_step(idx - 1)
        self.status_var.set(f"Captured Step {idx}: {step.get('title', '')}")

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
            return
        new_idx = min(self.selected_idx, len(steps) - 1)
        self._refresh_steps_list()
        self._select_step(new_idx)

    def _sync_meta(self, key: str) -> None:
        self.project["meta"][key] = self.meta_vars[key].get()

    def _sync_objective(self) -> None:
        self.project["meta"]["objective"] = self.meta_obj_text.get("1.0", "end-1c")

    # ------------------------------------------------------------------ Save / Load / Export
    def _safe_guide_filename(self) -> str:
        default_name = (self.project["meta"].get("title") or "Untitled_Guide").strip()
        return "".join(c if c.isalnum() or c in " -_" else "_" for c in default_name).strip() or "Untitled_Guide"

    def save_current_step_as(self, out_path: Optional[str] = None) -> Optional[str]:
        step = self._get_selected_step()
        if step is None or self.selected_idx is None:
            messagebox.showwarning("No Step Selected", "Please select a step first before saving it.")
            return None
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
            self.status_var.set(f"Saved step: {saved}")
        return saved

    def save_current_image_as(self) -> Optional[str]:
        return self.save_current_step_as()

    def save_word(self, out_docx: Optional[str] = None) -> Optional[str]:
        if not self.project["steps"]:
            messagebox.showwarning("No Steps", "Please record or import at least one step before saving.")
            return None
        interactive = out_docx is None
        if out_docx is None:
            out_docx = filedialog.asksaveasfilename(
                title="Save Guide as Word Document (.docx)",
                initialdir=EXPORTS_ROOT,
                initialfile=f"{self._safe_guide_filename()}.docx",
                defaultextension=".docx",
                filetypes=[("Word Document", "*.docx")],
            )
            if not out_docx:
                return None

        try:
            self.status_var.set("Generating Word document (.docx)...")
            self.root.update_idletasks()
            export_docx(self.project, out_docx, progress_cb=lambda m: self.status_var.set(m))
            self.status_var.set(f"Saved Word document: {out_docx}")
            if interactive and messagebox.askyesno(
                "Word Document Saved",
                f"Saved Word guide:\n\n{out_docx}\n\nOpen it now?",
            ):
                _open_file_cross_platform(out_docx)
            return out_docx
        except Exception as exc:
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
                initialdir=EXPORTS_ROOT,
                initialfile=f"{self._safe_guide_filename()}.pdf",
                defaultextension=".pdf",
                filetypes=[("PDF Document", "*.pdf")],
            )
            if not out_pdf:
                return None

        try:
            self.status_var.set("Generating PDF document (.pdf)...")
            self.root.update_idletasks()
            export_pdf(self.project, out_pdf, progress_cb=lambda m: self.status_var.set(m))
            self.status_var.set(f"Saved PDF document: {out_pdf}")
            if interactive and messagebox.askyesno(
                "PDF Saved",
                f"Saved PDF guide:\n\n{out_pdf}\n\nOpen it now?",
            ):
                _open_file_cross_platform(out_pdf)
            return out_pdf
        except Exception as exc:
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
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.project, f, indent=2)
        self.status_var.set(f"Project saved: {path}")

    def load_project(self) -> None:
        path = filedialog.askopenfilename(
            initialdir=PROJECTS_ROOT,
            filetypes=[("StepGuide Project", "*.json")],
        )
        if not path:
            return
        with open(path, "r", encoding="utf-8") as f:
            self.project = json.load(f)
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
        self.status_var.set(f"Loaded project: {path}")

    def export_all(self) -> None:
        if not self.project["steps"]:
            messagebox.showwarning("No Steps", "Please record or import at least one step before exporting.")
            return

        out_pdf = filedialog.asksaveasfilename(
            title="Choose Output PDF Name (DOCX, PPTX, MD & HTML saved alongside it)",
            initialdir=EXPORTS_ROOT,
            initialfile=f"{self._safe_guide_filename()}.pdf",
            defaultextension=".pdf",
            filetypes=[("PDF Document", "*.pdf")],
        )
        if not out_pdf:
            return

        base = os.path.splitext(out_pdf)[0]
        out_docx = f"{base}.docx"
        out_pptx = f"{base}.pptx"
        out_md = f"{base}.md"
        out_html = f"{base}.html"

        try:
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

            self.status_var.set(f"Exported: {os.path.basename(out_pdf)}, .docx, .pptx, .md, .html")
            if messagebox.askyesno(
                "Export Complete",
                (
                    "Successfully created:\n\n"
                    f"• PDF:  {out_pdf}\n"
                    f"• DOCX: {out_docx}\n"
                    f"• PPTX: {out_pptx}\n"
                    f"• MD:   {out_md}\n"
                    f"• HTML: {out_html}\n\n"
                    "Open the PDF now?"
                ),
            ):
                _open_file_cross_platform(out_pdf)
        except Exception as exc:
            messagebox.showerror("Export Error", f"Failed to export guide:\n{exc}")
            self.status_var.set("Export failed.")

    # ------------------------------------------------------------------ Auto-Updater
    def _post_ui(self, fn: Callable[..., None], *args) -> None:
        if self._closing:
            return
        try:
            self.root.after(0, lambda: (not self._closing) and fn(*args))
        except tk.TclError:
            pass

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

    def _update_worker(self, manual: bool) -> None:
        try:
            update_info = check_for_updates(timeout=5.0)
            if not update_info:
                if manual:
                    self._post_ui(self._notify_up_to_date)
                return

            ver = update_info.get("version", "latest")
            if not manual and not self.auto_update_var.get():
                return
            if not manual and self.listener.recording:
                return

            self._post_ui(self.status_var.set, f"Update {ver} found. Downloading...")
            ok, msg = download_and_apply_update(
                update_info,
                progress_cb=lambda m: self._post_ui(self.status_var.set, m),
                auto_relaunch=True,
                on_exit=lambda: self._post_ui(self._exit_for_update),
            )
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
        self._on_close()

    def _relaunch_source_app(self) -> None:
        self._closing = True
        self.listener.stop()
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        os.execv(sys.executable, [sys.executable] + sys.argv)

    def _on_close(self) -> None:
        self._closing = True
        self.listener.stop()
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def main() -> None:
    root = tk.Tk()
    StepGuideApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
