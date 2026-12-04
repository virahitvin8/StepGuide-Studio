"""Cross-platform screen capture listener, window-lock filtering, and Pillow annotation renderer."""

from __future__ import annotations

import math
import os
import sys
import threading
import time
from typing import Callable, Optional

from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pynput import keyboard, mouse

from stylus_engine import composite_with_glow, render_stylus_overlay
from platform_hooks import (
    _normalize_win_id,
    capture_monitor_at,
    get_active_window_info,
    list_open_windows,
    normalize_app_name,
)

__all__ = [
    "FONT_CANDIDATES",
    "GlobalStepListener",
    "capture_monitor_at",
    "get_active_window_info",
    "get_tk_font_family",
    "is_window_match",
    "list_open_windows",
    "load_font",
    "normalize_app_name",
    "render_annotated_image",
]


def _build_font_candidates() -> list[str]:
    """Return ordered TrueType font paths/names prioritized for the current OS."""
    win_fonts = [
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "segoeuib.ttf"),
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "segoeui.ttf"),
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "arialbd.ttf"),
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "arial.ttf"),
        "segoeuib.ttf",
        "segoeui.ttf",
        "arialbd.ttf",
        "arial.ttf",
    ]
    mac_fonts = [
        "/System/Library/Fonts/SFNS.ttf",
        "/System/Library/Fonts/SFNSText.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
        "/Library/Fonts/Arial Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
    ]
    linux_fonts = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
        "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
    ]
    if sys.platform == "win32":
        return win_fonts + linux_fonts + mac_fonts
    if sys.platform == "darwin":
        return mac_fonts + linux_fonts + win_fonts
    return linux_fonts + win_fonts + mac_fonts


FONT_CANDIDATES = _build_font_candidates()


def get_tk_font_family() -> str:
    """Return a clean UI font family name suitable for Tkinter on the current OS."""
    if sys.platform == "win32":
        return "Segoe UI"
    if sys.platform == "darwin":
        return "Helvetica Neue"
    return "DejaVu Sans"


def load_font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    """Load a bold cross-platform TrueType font with fallback to Pillow's default font."""
    for candidate in FONT_CANDIDATES:
        try:
            if os.path.isabs(candidate) and not os.path.exists(candidate):
                continue
            return ImageFont.truetype(candidate, size=size)
        except OSError:
            continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _hex_to_rgba(hex_color: str, alpha: int) -> tuple[int, int, int, int]:
    """Convert a #RRGGBB color string to an RGBA tuple, defaulting to red on invalid input."""
    cleaned = str(hex_color or "").strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(c * 2 for c in cleaned)
    if len(cleaned) == 6:
        try:
            r = int(cleaned[0:2], 16)
            g = int(cleaned[2:4], 16)
            b = int(cleaned[4:6], 16)
            return (r, g, b, alpha)
        except ValueError:
            pass
    return (229, 57, 53, alpha)


def is_window_match(
    active_win: Optional[dict[str, str]],
    locked_win: Optional[dict[str, str]],
) -> bool:
    """Return True if active_win matches locked_win (or if no lock is configured)."""
    if not locked_win:
        return True
    if not active_win:
        return False

    locked_id = _normalize_win_id(str(locked_win.get("win_id") or ""))
    active_id = _normalize_win_id(str(active_win.get("win_id") or ""))
    locked_app = str(locked_win.get("app") or "").strip().lower()
    active_app = str(active_win.get("app") or "").strip().lower()
    locked_title = str(locked_win.get("title") or "").strip()
    active_title = str(active_win.get("title") or "").strip()

    if locked_id:
        if not active_id or active_id != locked_id:
            return False
    elif locked_app:
        if active_app != locked_app:
            return False

    if locked_app and active_app and locked_app != "desktop" and active_app != locked_app:
        return False

    if locked_title and locked_win.get("match_title", True):
        if active_title != locked_title:
            return False

    return True


def _draw_arrow(draw: ImageDraw.ImageDraw, x1: int, y1: int, x2: int, y2: int, color: str, width: int) -> None:
    """Draw a crisp vector arrow with a white halo outline for visibility on dark or light backgrounds."""
    draw.line([(x1, y1), (x2, y2)], fill="#FFFFFF", width=width + 3)
    draw.line([(x1, y1), (x2, y2)], fill=color, width=width)
    angle = math.atan2(y2 - y1, x2 - x1)
    head_len = max(16, width * 4)
    head_angle = math.pi / 6
    p1 = (x2 - head_len * math.cos(angle - head_angle), y2 - head_len * math.sin(angle - head_angle))
    p2 = (x2 - head_len * math.cos(angle + head_angle), y2 - head_len * math.sin(angle + head_angle))
    draw.polygon([(x2, y2), p1, p2], fill=color, outline="#FFFFFF")


def _draw_badge(draw: ImageDraw.ImageDraw, cx: int, cy: int, label: str, color: str, radius: int = 16) -> None:
    """Draw a circular numbered badge with white border and centered label."""
    draw.ellipse(
        [cx - radius - 2, cy - radius - 2, cx + radius + 2, cy + radius + 2],
        fill="#FFFFFF",
    )
    draw.ellipse(
        [cx - radius, cy - radius, cx + radius, cy + radius],
        fill=color,
    )
    font = load_font(max(13, int(radius * 1.1)))
    bbox = draw.textbbox((0, 0), label, font=font)
    tx = cx - (bbox[0] + bbox[2]) / 2
    ty = cy - (bbox[1] + bbox[3]) / 2
    draw.text((tx, ty), label, fill="#FFFFFF", font=font)


def _draw_callout(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    text: str,
    color: str,
    img_w: int,
    img_h: int,
    hello_style: bool = False,
) -> None:
    """Draw a smooth rounded callout pill box with readable text."""
    font = load_font(16 if hello_style else 15)
    pad_x, pad_y = (14, 9) if hello_style else (12, 8)
    bbox = draw.textbbox((0, 0), text, font=font)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    box_w = tw + pad_x * 2
    box_h = th + pad_y * 2
    x1 = max(6, min(max(6, img_w - box_w - 6), x))
    y1 = max(6, min(max(6, img_h - box_h - 6), y))
    x2 = x1 + box_w
    y2 = y1 + box_h
    rad = min(16, box_h // 2) if hello_style else 8
    fill_col = (15, 23, 42, 238) if hello_style else (255, 255, 255, 242)
    text_col = "#F8FAFC" if hello_style else "#0F172A"
    draw.rounded_rectangle([x1, y1, x2, y2], radius=rad, fill=fill_col, outline=color, width=3)
    draw.text((x1 + pad_x - bbox[0], y1 + pad_y - bbox[1]), text, fill=text_col, font=font)


def render_annotations_onto_overlay(
    overlay: Image.Image,
    annotations: list[dict],
) -> tuple[Image.Image, bool]:
    """Render vector/stylus/glow annotations onto an RGBA overlay; returns (overlay, has_vectors)."""
    img_w, img_h = overlay.size
    has_vectors = False

    for ann in annotations:
        atype = ann.get("type")
        if atype == "blur":
            continue
        color = ann.get("color", "#E53935")
        width = int(ann.get("width", 4))
        glow = bool(ann.get("glow", False))

        updated = render_stylus_overlay(overlay, ann, _draw_badge)
        if updated is not None:
            overlay = updated
            has_vectors = True
            continue

        if atype == "box":
            has_vectors = True
            x1, x2 = sorted((int(ann["x1"]), int(ann["x2"])))
            y1, y2 = sorted((int(ann["y1"]), int(ann["y2"])))
            if glow:
                rad = min(14, max(4, min(x2 - x1, y2 - y1) // 5))
                def _draw_box(d: ImageDraw.ImageDraw, is_glow: bool, _x1=x1, _y1=y1, _x2=x2, _y2=y2, _c=color, _w=width, _r=rad) -> None:
                    if is_glow:
                        d.rounded_rectangle([_x1, _y1, _x2, _y2], radius=_r, outline=_hex_to_rgba(_c, 195), width=_w + 6)
                    else:
                        d.rounded_rectangle([_x1 - 1, _y1 - 1, _x2 + 1, _y2 + 1], radius=_r, outline="#FFFFFF", width=_w + 2)
                        d.rounded_rectangle([_x1, _y1, _x2, _y2], radius=_r, fill=_hex_to_rgba(_c, 28), outline=_c, width=_w)
                overlay = composite_with_glow(overlay, _draw_box, color, glow=True, glow_radius=10, shadow=False)
                if ann.get("label"):
                    _draw_badge(ImageDraw.Draw(overlay), max(18, x1), max(18, y1), str(ann["label"]), color, radius=15)
            else:
                odraw = ImageDraw.Draw(overlay)
                odraw.rectangle([x1 - 1, y1 - 1, x2 + 1, y2 + 1], outline="#FFFFFF", width=width + 2)
                odraw.rectangle([x1, y1, x2, y2], fill=_hex_to_rgba(color, 28), outline=color, width=width)
                if ann.get("label"):
                    _draw_badge(odraw, max(18, x1), max(18, y1), str(ann["label"]), color, radius=15)

        elif atype == "click":
            has_vectors = True
            cx, cy = int(ann["x"]), int(ann["y"])
            if glow:
                def _draw_click(d: ImageDraw.ImageDraw, is_glow: bool, _cx=cx, _cy=cy, _c=color) -> None:
                    if is_glow:
                        d.ellipse([_cx - 24, _cy - 24, _cx + 24, _cy + 24], outline=_hex_to_rgba(_c, 200), width=6)
                    else:
                        d.ellipse([_cx - 22, _cy - 22, _cx + 22, _cy + 22], fill=_hex_to_rgba(_c, 44), outline=_c, width=3)
                        d.ellipse([_cx - 6, _cy - 6, _cx + 6, _cy + 6], fill=_c, outline="#FFFFFF", width=2)
                overlay = composite_with_glow(overlay, _draw_click, color, glow=True, glow_radius=10, shadow=False)
                if ann.get("label"):
                    bx = min(img_w - 20, cx + 24)
                    by = max(20, cy - 22)
                    _draw_badge(ImageDraw.Draw(overlay), bx, by, str(ann["label"]), color, radius=15)
            else:
                odraw = ImageDraw.Draw(overlay)
                odraw.ellipse([cx - 22, cy - 22, cx + 22, cy + 22], fill=_hex_to_rgba(color, 44), outline=color, width=3)
                odraw.ellipse([cx - 6, cy - 6, cx + 6, cy + 6], fill=color, outline="#FFFFFF", width=2)
                if ann.get("label"):
                    bx = min(img_w - 20, cx + 24)
                    by = max(20, cy - 22)
                    _draw_badge(odraw, bx, by, str(ann["label"]), color, radius=15)

        elif atype == "arrow":
            has_vectors = True
            x1, y1, x2, y2 = int(ann["x1"]), int(ann["y1"]), int(ann["x2"]), int(ann["y2"])
            if glow:
                def _draw_arr(d: ImageDraw.ImageDraw, is_glow: bool, _x1=x1, _y1=y1, _x2=x2, _y2=y2, _c=color, _w=width) -> None:
                    if is_glow:
                        d.line([(_x1, _y1), (_x2, _y2)], fill=_hex_to_rgba(_c, 195), width=_w + 7)
                    else:
                        _draw_arrow(d, _x1, _y1, _x2, _y2, _c, _w)
                overlay = composite_with_glow(overlay, _draw_arr, color, glow=True, glow_radius=9, shadow=True)
            else:
                _draw_arrow(ImageDraw.Draw(overlay), x1, y1, x2, y2, color, width)

        elif atype == "badge":
            has_vectors = True
            _draw_badge(ImageDraw.Draw(overlay), int(ann["x"]), int(ann["y"]), str(ann.get("label", "1")), color, radius=16)

        elif atype == "callout":
            text = str(ann.get("text", "")).strip()
            if text:
                has_vectors = True
                hello_style = ann.get("style") == "hello"
                cx, cy = int(ann["x"]), int(ann["y"])
                if glow or hello_style:
                    def _draw_co(d: ImageDraw.ImageDraw, is_glow: bool, _x=cx, _y=cy, _t=text, _c=color, _hs=hello_style) -> None:
                        _draw_callout(d, _x, _y, _t, _c, img_w, img_h, hello_style=_hs)
                    overlay = composite_with_glow(overlay, _draw_co, color, glow=glow, glow_radius=8, shadow=True)
                else:
                    _draw_callout(ImageDraw.Draw(overlay), cx, cy, text, color, img_w, img_h, hello_style=False)

    return overlay, has_vectors


def render_annotated_image(
    raw_path: str | os.PathLike[str],
    annotations: list[dict],
    crop: Optional[list[int]] = None,
) -> Image.Image:
    """Render all annotations onto a copy of raw_path, then apply optional crop [x1, y1, x2, y2]."""
    with Image.open(raw_path) as src:
        img = src.convert("RGBA")

    # Apply blur regions first on the base image
    for ann in annotations:
        if ann.get("type") == "blur":
            x1, x2 = sorted((int(ann["x1"]), int(ann["x2"])))
            y1, y2 = sorted((int(ann["y1"]), int(ann["y2"])))
            x1, y1 = max(0, x1), max(0, y1)
            x2, y2 = min(img.width, x2), min(img.height, y2)
            if x2 - x1 > 4 and y2 - y1 > 4:
                patch = img.crop((x1, y1, x2, y2)).filter(ImageFilter.GaussianBlur(radius=12))
                img.paste(patch, (x1, y1))

    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    overlay, _ = render_annotations_onto_overlay(overlay, annotations)
    composed = Image.alpha_composite(img, overlay).convert("RGB")

    if crop and len(crop) == 4:
        cx1, cx2 = sorted((int(crop[0]), int(crop[2])))
        cy1, cy2 = sorted((int(crop[1]), int(crop[3])))
        cx1 = max(0, cx1)
        cy1 = max(0, cy1)
        cx2 = min(composed.width, cx2)
        cy2 = min(composed.height, cy2)
        if cx2 - cx1 > 20 and cy2 - cy1 > 20:
            composed = composed.crop((cx1, cy1, cx2, cy2))

    return composed


class GlobalStepListener:
    """Listens for global mouse clicks/drags and menu-safe hotkeys across platforms."""

    def __init__(
        self,
        on_capture: Callable[[Image.Image, Optional[dict], dict[str, str]], None],
        is_excluded_point: Callable[[int, int], bool],
        on_toggle_pause: Optional[Callable[[], None]] = None,
        capture_on_click: bool = True,
        locked_window: Optional[dict[str, str]] = None,
    ) -> None:
        self.on_capture = on_capture
        self.is_excluded_point = is_excluded_point
        self.on_toggle_pause = on_toggle_pause

        self.recording = False
        self.paused = False
        self.capture_on_click = capture_on_click
        self.locked_window: Optional[dict[str, str]] = locked_window
        self._lock = threading.Lock()
        self._press_state: Optional[dict] = None
        self._last_capture_ts = 0.0

        self._mouse_listener: Optional[mouse.Listener] = None
        self._key_listener: Optional[keyboard.Listener] = None
        self._mouse_ctrl = mouse.Controller()

    def start(self) -> None:
        """Start background mouse and keyboard listeners."""
        if self._mouse_listener is None:
            self._mouse_listener = mouse.Listener(on_click=self._handle_click)
            self._mouse_listener.daemon = True
            self._mouse_listener.start()
        if self._key_listener is None:
            self._key_listener = keyboard.Listener(on_press=self._handle_key)
            self._key_listener.daemon = True
            self._key_listener.start()

    def stop(self) -> None:
        """Stop background listeners."""
        if self._mouse_listener:
            self._mouse_listener.stop()
            self._mouse_listener = None
        if self._key_listener:
            self._key_listener.stop()
            self._key_listener = None

    def _handle_click(self, x: int, y: int, button: mouse.Button, pressed: bool) -> None:
        if not self.recording or self.paused or not self.capture_on_click:
            return
        if button not in (mouse.Button.left, mouse.Button.right):
            return
        if self.is_excluded_point(int(x), int(y)):
            if pressed:
                with self._lock:
                    self._press_state = None
            return

        locked = self.locked_window
        btn_name = "right" if button == mouse.Button.right else "left"

        if pressed:
            now = time.monotonic()
            if now - self._last_capture_ts < 0.35:
                return
            try:
                win = get_active_window_info()
                if locked and not is_window_match(win, locked):
                    # Defer screenshot capture: ignore clicks in other windows, recheck on release
                    with self._lock:
                        self._press_state = {
                            "x": int(x),
                            "y": int(y),
                            "button": btn_name,
                            "pending_recheck": True,
                        }
                    return
                img, ox, oy = capture_monitor_at(int(x), int(y))
                with self._lock:
                    self._press_state = {
                        "x": int(x),
                        "y": int(y),
                        "ox": ox,
                        "oy": oy,
                        "button": btn_name,
                        "img": img,
                        "win": win,
                        "pending_recheck": False,
                    }
            except Exception:
                with self._lock:
                    self._press_state = None
            return

        with self._lock:
            state = self._press_state
            self._press_state = None
        if not state:
            return

        if locked:
            win_release = get_active_window_info()
            if not is_window_match(win_release, locked):
                return
            if state.get("pending_recheck"):
                try:
                    img, ox, oy = capture_monitor_at(int(x), int(y))
                except Exception:
                    return
                state["img"] = img
                state["ox"] = ox
                state["oy"] = oy
                state["win"] = win_release

        dx = abs(int(x) - state["x"])
        dy = abs(int(y) - state["y"])
        self._last_capture_ts = time.monotonic()

        if dx > 24 or dy > 24:
            try:
                post_img, ox, oy = capture_monitor_at(int(x), int(y))
            except Exception:
                post_img, ox, oy = state["img"], state["ox"], state["oy"]
            ann = {
                "type": "box",
                "x1": state["x"] - ox,
                "y1": state["y"] - oy,
                "x2": int(x) - ox,
                "y2": int(y) - oy,
                "color": "#E53935",
                "width": 4,
                "kind": "drag",
            }
            self.on_capture(post_img, ann, state["win"])
        else:
            ann = {
                "type": "click",
                "x": state["x"] - state["ox"],
                "y": state["y"] - state["oy"],
                "color": "#E53935",
                "button": state["button"],
            }
            self.on_capture(state["img"], ann, state["win"])

    def _handle_key(self, key: keyboard.Key | keyboard.KeyCode) -> None:
        # F8 = Clean full-screen snap without cursor marker (no overlay, menus stay open)
        # F9 = Menu-safe snap WITH cursor marker
        # F10 = Pause / Resume auto-click capture
        if not self.recording:
            return
        if key == keyboard.Key.f8:
            self.capture_clean_fullscreen()
        elif key == keyboard.Key.f9:
            self.capture_manual_at_cursor()
        elif key == keyboard.Key.f10 and self.on_toggle_pause:
            self.on_toggle_pause()

    def capture_clean_fullscreen(self) -> None:
        """Capture monitor containing cursor cleanly without adding a click marker."""
        try:
            cx, cy = self._mouse_ctrl.position
            img, _, _ = capture_monitor_at(int(cx), int(cy))
            win = get_active_window_info()
            self.on_capture(img, None, win)
        except Exception:
            pass

    def capture_manual_at_cursor(self) -> None:
        """Capture current screen and cursor position without altering focus."""
        try:
            cx, cy = self._mouse_ctrl.position
            cx, cy = int(cx), int(cy)
            img, ox, oy = capture_monitor_at(cx, cy)
            win = get_active_window_info()
            ann = {
                "type": "click",
                "x": cx - ox,
                "y": cy - oy,
                "color": "#E53935",
                "button": "hotkey",
            }
            self.on_capture(img, ann, win)
        except Exception:
            pass
