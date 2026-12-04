"""Screen video recorder and Screen-Studio-style timeline renderer (speed, zoom, annotations)."""

from __future__ import annotations

import bisect
import inspect
import json
import os
import shutil
import subprocess
import threading
import time
from pathlib import Path
from typing import Callable, Optional

from PIL import Image, ImageDraw, ImageFilter

from capture import _draw_arrow, _draw_badge, _draw_callout, _hex_to_rgba, load_font, render_annotated_image
from platform_hooks import capture_monitor_at


def get_ffmpeg_exe() -> str:
    """Return a working ffmpeg binary path via imageio-ffmpeg or system PATH."""
    try:
        import imageio_ffmpeg  # type: ignore

        exe = imageio_ffmpeg.get_ffmpeg_exe()
        if exe and os.path.exists(exe):
            return exe
    except Exception:
        pass

    sys_ffmpeg = shutil.which("ffmpeg")
    if sys_ffmpeg:
        return sys_ffmpeg
    raise RuntimeError("FFmpeg executable not found. Install imageio-ffmpeg or ffmpeg.")


def _emit_progress(progress_cb: Optional[Callable[..., None]], msg: str, current: int = 0, total: int = 0) -> None:
    """Notify progress_cb whether it expects (msg) or (current, total, msg)."""
    if not progress_cb:
        return
    try:
        sig = inspect.signature(progress_cb)
        params = [
            p
            for p in sig.parameters.values()
            if p.kind in (p.POSITIONAL_ONLY, p.POSITIONAL_OR_KEYWORD)
        ]
        has_varargs = any(p.kind == p.VAR_POSITIONAL for p in sig.parameters.values())
        if has_varargs or len(params) == 1:
            progress_cb(msg)
        elif len(params) == 2:
            progress_cb(current, total)
        else:
            progress_cb(current, total, msg)
    except Exception:
        pass


def _fit_even_dimensions(w: int, h: int, max_w: int = 1920, max_h: int = 1080) -> tuple[int, int]:
    """Scale (w, h) to fit within (max_w, max_h) while guaranteeing positive even dimensions."""
    if w <= 0 or h <= 0:
        return 1280, 720
    scale = min(1.0, max_w / w, max_h / h)
    nw = max(2, int(round(w * scale)))
    nh = max(2, int(round(h * scale)))
    nw -= nw % 2
    nh -= nh % 2
    return max(2, nw), max(2, nh)


class ScreenVideoRecorder:
    """Background screen frame recorder with pause/resume, window-lock gating, and step markers."""

    def __init__(
        self,
        target_fps: float = 9.0,
        max_width: int = 1920,
        max_height: int = 1080,
        jpeg_quality: int = 82,
        is_allowed_cb: Optional[Callable[[], bool]] = None,
        monitor_point_cb: Optional[Callable[[], Optional[tuple[int, int]]]] = None,
    ) -> None:
        self.target_fps = max(1.0, min(30.0, float(target_fps)))
        self.max_width = int(max_width)
        self.max_height = int(max_height)
        self.jpeg_quality = max(40, min(95, int(jpeg_quality)))
        self.is_allowed_cb = is_allowed_cb
        self.monitor_point_cb = monitor_point_cb

        self._lock = threading.Lock()
        self._stop_event = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._frames_dir: Optional[Path] = None

        self._recording = False
        self._paused = False
        self._frames: list[dict] = []
        self._markers: list[dict] = []
        self._elapsed_t = 0.0
        self._last_tick = 0.0
        self._out_size: tuple[int, int] = (0, 0)
        self._last_monitor: tuple[int, int, int, int] = (0, 0, 1920, 1080)

    def start(self, frames_dir: str) -> None:
        """Start capturing JPEG frames in a background thread into frames_dir."""
        self.stop()
        out_dir = Path(frames_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        with self._lock:
            self._frames_dir = out_dir
            self._frames = []
            self._markers = []
            self._elapsed_t = 0.0
            self._last_tick = time.monotonic()
            self._paused = False
            self._recording = True
            self._out_size = (0, 0)
        self._stop_event.clear()
        self._thread = threading.Thread(target=self._capture_loop, name="ScreenVideoRecorder", daemon=True)
        self._thread.start()

    def pause(self) -> None:
        """Pause active video frame recording."""
        with self._lock:
            self._paused = True

    def resume(self) -> None:
        """Resume active video frame recording without creating a timestamp jump."""
        with self._lock:
            self._paused = False
            self._last_tick = time.monotonic()

    def _advance_elapsed_locked(self) -> float:
        now = time.monotonic()
        dt = max(0.0, min(0.5, now - self._last_tick))
        self._last_tick = now
        self._elapsed_t += dt
        return self._elapsed_t

    def record_step_marker(
        self,
        step_idx: int,
        x: Optional[int] = None,
        y: Optional[int] = None,
        local_coords: bool = False,
    ) -> None:
        """Record a step timestamp and normalized focus coordinates on the video timeline."""
        if not self._recording:
            return
        if self.is_allowed_cb is not None:
            try:
                if not self.is_allowed_cb():
                    return
            except Exception:
                return

        with self._lock:
            t_now = self._elapsed_t
            ox, oy, mon_w, mon_h = self._last_monitor
            nx, ny = 0.5, 0.5
            if x is not None and y is not None and mon_w > 0 and mon_h > 0:
                rel_x = float(x) if local_coords else (float(x) - ox)
                rel_y = float(y) if local_coords else (float(y) - oy)
                nx = max(0.05, min(0.95, rel_x / mon_w))
                ny = max(0.05, min(0.95, rel_y / mon_h))
            self._markers.append(
                {
                    "step_idx": int(step_idx),
                    "t": round(t_now, 4),
                    "x": int(x) if x is not None else None,
                    "y": int(y) if y is not None else None,
                    "nx": round(nx, 4),
                    "ny": round(ny, 4),
                }
            )

    def _capture_loop(self) -> None:
        interval = 1.0 / self.target_fps
        frame_num = 0
        while not self._stop_event.is_set():
            loop_start = time.monotonic()
            with self._lock:
                paused = self._paused
                frames_dir = self._frames_dir
                if paused:
                    self._last_tick = loop_start

            allowed = True
            if not paused and self.is_allowed_cb is not None:
                try:
                    allowed = bool(self.is_allowed_cb())
                except Exception:
                    allowed = False

            if not paused and allowed and frames_dir is not None:
                try:
                    pt = self.monitor_point_cb() if self.monitor_point_cb else None
                    px, py = pt if pt else (None, None)
                    img, ox, oy = capture_monitor_at(px, py)
                    mon_w, mon_h = img.size
                    out_w, out_h = _fit_even_dimensions(mon_w, mon_h, self.max_width, self.max_height)
                    if (mon_w, mon_h) != (out_w, out_h):
                        save_img = img.resize((out_w, out_h), Image.Resampling.BILINEAR)
                    else:
                        save_img = img

                    frame_num += 1
                    frame_path = frames_dir / f"frame_{frame_num:06d}.jpg"
                    save_img.save(frame_path, "JPEG", quality=self.jpeg_quality)

                    with self._lock:
                        t_stamp = self._advance_elapsed_locked()
                        self._out_size = (out_w, out_h)
                        self._last_monitor = (ox, oy, mon_w, mon_h)
                        self._frames.append(
                            {
                                "path": str(frame_path),
                                "t": round(t_stamp, 4),
                                "ox": ox,
                                "oy": oy,
                                "mon_w": mon_w,
                                "mon_h": mon_h,
                            }
                        )
                except Exception:
                    pass
            elif not paused:
                with self._lock:
                    self._last_tick = time.monotonic()

            elapsed = time.monotonic() - loop_start
            wait_s = max(0.01, interval - elapsed)
            self._stop_event.wait(wait_s)

    def stop(self) -> dict:
        """Stop recording, persist timeline.json, and return the recorded metadata dictionary."""
        self._stop_event.set()
        if self._thread and self._thread.is_alive():
            self._thread.join(timeout=2.5)
        self._thread = None

        with self._lock:
            self._recording = False
            frames = list(self._frames)
            markers = list(self._markers)
            frames_dir = self._frames_dir
            duration = round(self._elapsed_t, 4)
            if frames and duration < frames[-1]["t"]:
                duration = float(frames[-1]["t"])
            if frames and duration <= 0.0:
                duration = round(len(frames) / self.target_fps, 4)
            width, height = self._out_size

        meta = {
            "frames_dir": str(frames_dir) if frames_dir else "",
            "frames": frames,
            "markers": markers,
            "duration": float(duration),
            "width": int(width),
            "height": int(height),
            "fps": float(self.target_fps),
        }
        if frames_dir is not None:
            try:
                (frames_dir / "timeline.json").write_text(json.dumps(meta, indent=2), encoding="utf-8")
            except Exception:
                pass
        return meta


def _infer_step_focus(step: dict, marker: Optional[dict] = None) -> tuple[float, float]:
    """Infer normalized (zoom_cx, zoom_cy) in 0..1 from a step marker or annotations."""
    if marker and marker.get("nx") is not None and marker.get("ny") is not None:
        return (
            max(0.05, min(0.95, float(marker["nx"]))),
            max(0.05, min(0.95, float(marker["ny"]))),
        )

    raw_path = step.get("raw_path") or ""
    img_w, img_h = 0, 0
    if raw_path and os.path.exists(raw_path):
        try:
            with Image.open(raw_path) as im:
                img_w, img_h = im.size
        except Exception:
            pass

    if img_w > 0 and img_h > 0:
        for ann in step.get("annotations") or []:
            atype = ann.get("type")
            if atype in ("click", "badge", "callout") and "x" in ann and "y" in ann:
                return (
                    max(0.05, min(0.95, float(ann["x"]) / img_w)),
                    max(0.05, min(0.95, float(ann["y"]) / img_h)),
                )
            if atype in ("box", "arrow") and "x1" in ann and "x2" in ann:
                cx = (float(ann["x1"]) + float(ann["x2"])) / 2.0
                cy = (float(ann["y1"]) + float(ann["y2"])) / 2.0
                return (
                    max(0.05, min(0.95, cx / img_w)),
                    max(0.05, min(0.95, cy / img_h)),
                )

    return 0.5, 0.5


def build_default_segments(project: dict, video_meta: Optional[dict] = None) -> list[dict]:
    """Build editable timeline segments from video_meta + project steps, or slide segments."""
    steps = list(project.get("steps") or [])
    frames = list((video_meta or {}).get("frames") or [])
    markers = sorted(list((video_meta or {}).get("markers") or []), key=lambda m: float(m.get("t", 0.0)))

    if not frames:
        segments: list[dict] = []
        slide_dur = 3.0
        for idx, step in enumerate(steps, start=1):
            cx, cy = _infer_step_focus(step)
            segments.append(
                {
                    "step_idx": idx,
                    "title": str(step.get("title") or f"Step {idx}"),
                    "start_t": round((idx - 1) * slide_dur, 3),
                    "end_t": round(idx * slide_dur, 3),
                    "speed": 1.0,
                    "zoom": 1.0,
                    "zoom_cx": round(cx, 4),
                    "zoom_cy": round(cy, 4),
                    "show_annotations": True,
                    "show_banner": True,
                }
            )
        return segments

    duration = float((video_meta or {}).get("duration") or 0.0)
    if duration <= 0.0:
        duration = float(frames[-1].get("t", 0.0)) + 0.5
    duration = max(0.5, duration)

    if not steps:
        title = str((project.get("meta") or {}).get("title") or "Recording")
        return [
            {
                "step_idx": 0,
                "title": title,
                "start_t": 0.0,
                "end_t": round(duration, 3),
                "speed": 1.0,
                "zoom": 1.0,
                "zoom_cx": 0.5,
                "zoom_cy": 0.5,
                "show_annotations": True,
                "show_banner": True,
            }
        ]

    marker_by_step = {int(m["step_idx"]): m for m in markers if "step_idx" in m}
    n_steps = len(steps)

    # Compute clean contiguous [start_t, end_t] boundaries covering [0.0, duration]
    if markers:
        step_times: list[float] = []
        for idx in range(1, n_steps + 1):
            if idx in marker_by_step:
                step_times.append(max(0.0, min(duration, float(marker_by_step[idx]["t"]))))
            elif idx - 1 < len(markers):
                step_times.append(max(0.0, min(duration, float(markers[idx - 1]["t"]))))
            else:
                step_times.append(duration * (idx / (n_steps + 1)))

        boundaries = [0.0]
        for i in range(n_steps - 1):
            mid = (step_times[i] + step_times[i + 1]) / 2.0
            mid = max(boundaries[-1] + 0.25, min(duration - 0.25 * (n_steps - 1 - i), mid))
            boundaries.append(round(mid, 3))
        boundaries.append(round(duration, 3))
    else:
        boundaries = [round(duration * i / n_steps, 3) for i in range(n_steps + 1)]

    segments = []
    for i, step in enumerate(steps):
        step_idx = i + 1
        marker = marker_by_step.get(step_idx)
        cx, cy = _infer_step_focus(step, marker)
        start_t = boundaries[i]
        end_t = max(start_t + 0.25, boundaries[i + 1])
        segments.append(
            {
                "step_idx": step_idx,
                "title": str(step.get("title") or f"Step {step_idx}"),
                "start_t": round(start_t, 3),
                "end_t": round(end_t, 3),
                "speed": 1.0,
                "zoom": 1.0,
                "zoom_cx": round(cx, 4),
                "zoom_cy": round(cy, 4),
                "show_annotations": True,
                "show_banner": True,
            }
        )
    return segments


def _ease_in_out_cubic(t: float) -> float:
    t = max(0.0, min(1.0, float(t)))
    if t < 0.5:
        return 4.0 * t * t * t
    return 1.0 - ((-2.0 * t + 2.0) ** 3) / 2.0


def _segment_zoom_at(local_t: float, total_dur: float, target_zoom: float) -> float:
    """Compute smooth ease-in-out zoom factor at local_t within a segment of total_dur."""
    if target_zoom <= 1.001 or total_dur <= 0.05:
        return 1.0
    ramp = min(0.45, total_dur * 0.28)
    if ramp <= 0.02:
        return target_zoom
    if local_t < ramp:
        weight = _ease_in_out_cubic(local_t / ramp)
    elif local_t > total_dur - ramp:
        weight = _ease_in_out_cubic((total_dur - local_t) / ramp)
    else:
        weight = 1.0
    return 1.0 + (target_zoom - 1.0) * weight


def _apply_zoom(img: Image.Image, zoom: float, cx_norm: float, cy_norm: float) -> Image.Image:
    """Zoom smoothly into (cx_norm, cy_norm) using sub-pixel floating-point transform."""
    zoom = max(1.0, min(3.5, float(zoom)))
    if zoom <= 1.001:
        return img
    cx_norm = max(0.0, min(1.0, float(cx_norm)))
    cy_norm = max(0.0, min(1.0, float(cy_norm)))
    w, h = img.size
    crop_w = max(16.0, w / zoom)
    crop_h = max(16.0, h / zoom)
    x1 = max(0.0, min(w - crop_w, cx_norm * w - crop_w / 2.0))
    y1 = max(0.0, min(h - crop_h, cy_norm * h - crop_h / 2.0))
    return img.transform(
        (w, h),
        Image.Transform.EXTENT,
        (x1, y1, x1 + crop_w, y1 + crop_h),
        resample=Image.Resampling.BILINEAR,
    )


def _scale_annotations(annotations: list[dict], sx: float, sy: float) -> list[dict]:
    """Scale annotation coordinates by (sx, sy) without mutating originals."""
    if abs(sx - 1.0) < 1e-4 and abs(sy - 1.0) < 1e-4:
        return annotations
    scaled: list[dict] = []
    for ann in annotations:
        copy = dict(ann)
        for key in ("x", "x1", "x2"):
            if key in copy:
                copy[key] = int(round(float(copy[key]) * sx))
        for key in ("y", "y1", "y2"):
            if key in copy:
                copy[key] = int(round(float(copy[key]) * sy))
        scaled.append(copy)
    return scaled


def _build_annotation_overlay(step: dict, out_w: int, out_h: int) -> tuple[list[dict], Optional[Image.Image]]:
    """Pre-render vector step annotations onto a transparent RGBA layer matching (out_w, out_h)."""
    annotations = list(step.get("annotations") or [])
    if not annotations:
        return [], None

    sx, sy = 1.0, 1.0
    raw_path = step.get("raw_path") or ""
    if raw_path and os.path.exists(raw_path):
        try:
            with Image.open(raw_path) as im:
                if im.width > 0 and im.height > 0:
                    sx = out_w / im.width
                    sy = out_h / im.height
        except Exception:
            pass

    scaled = _scale_annotations(annotations, sx, sy)
    blurs = [ann for ann in scaled if ann.get("type") == "blur"]

    overlay = Image.new("RGBA", (out_w, out_h), (0, 0, 0, 0))
    odraw = ImageDraw.Draw(overlay)
    has_vectors = False

    for ann in scaled:
        atype = ann.get("type")
        color = ann.get("color", "#E53935")
        width = max(2, int(round(int(ann.get("width", 4)) * min(sx, sy))))
        if atype == "box":
            has_vectors = True
            x1, x2 = sorted((int(ann["x1"]), int(ann["x2"])))
            y1, y2 = sorted((int(ann["y1"]), int(ann["y2"])))
            odraw.rectangle([x1 - 1, y1 - 1, x2 + 1, y2 + 1], outline="#FFFFFF", width=width + 2)
            odraw.rectangle([x1, y1, x2, y2], fill=_hex_to_rgba(color, 28), outline=color, width=width)
            if ann.get("label"):
                _draw_badge(odraw, max(18, x1), max(18, y1), str(ann["label"]), color, radius=15)
        elif atype == "click":
            has_vectors = True
            cx, cy = int(ann["x"]), int(ann["y"])
            odraw.ellipse([cx - 22, cy - 22, cx + 22, cy + 22], fill=_hex_to_rgba(color, 44), outline=color, width=3)
            odraw.ellipse([cx - 6, cy - 6, cx + 6, cy + 6], fill=color, outline="#FFFFFF", width=2)
            if ann.get("label"):
                bx = min(out_w - 20, cx + 24)
                by = max(20, cy - 22)
                _draw_badge(odraw, bx, by, str(ann["label"]), color, radius=15)
        elif atype == "arrow":
            has_vectors = True
            _draw_arrow(odraw, int(ann["x1"]), int(ann["y1"]), int(ann["x2"]), int(ann["y2"]), color, width)
        elif atype == "badge":
            has_vectors = True
            _draw_badge(odraw, int(ann["x"]), int(ann["y"]), str(ann.get("label", "1")), color, radius=16)
        elif atype == "callout":
            text = str(ann.get("text", "")).strip()
            if text:
                has_vectors = True
                _draw_callout(odraw, int(ann["x"]), int(ann["y"]), text, color, out_w, out_h)

    return blurs, (overlay if has_vectors else None)


def _apply_blurs(frame: Image.Image, blurs: list[dict]) -> Image.Image:
    if not blurs:
        return frame
    out = frame.copy()
    for ann in blurs:
        x1, x2 = sorted((int(ann["x1"]), int(ann["x2"])))
        y1, y2 = sorted((int(ann["y1"]), int(ann["y2"])))
        x1, y1 = max(0, x1), max(0, y1)
        x2, y2 = min(out.width, x2), min(out.height, y2)
        if x2 - x1 > 4 and y2 - y1 > 4:
            patch = out.crop((x1, y1, x2, y2)).filter(ImageFilter.GaussianBlur(radius=12))
            out.paste(patch, (x1, y1))
    return out


def _build_banner_overlay(step_idx: int, title: str, out_w: int, out_h: int) -> Optional[Image.Image]:
    """Build a crisp lower-third RGBA banner card for a step."""
    clean_title = str(title or "").strip()
    if not clean_title and step_idx <= 0:
        return None
    label_text = clean_title or f"Step {step_idx}"
    if step_idx > 0 and not label_text.lower().startswith(f"step {step_idx}"):
        label_text = f"Step {step_idx}: {label_text}"

    font_size = max(16, min(26, int(out_h * 0.025)))
    font = load_font(font_size)
    dummy = Image.new("RGBA", (out_w, 80))
    ddraw = ImageDraw.Draw(dummy)
    bbox = ddraw.textbbox((0, 0), label_text, font=font)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]

    badge_r = max(14, int(font_size * 0.8)) if step_idx > 0 else 0
    left_pad = 16
    gap = 12 if step_idx > 0 else 0
    right_pad = 20
    pad_y = 12
    card_w = min(out_w - 40, left_pad + (badge_r * 2) + gap + tw + right_pad)
    card_h = max(badge_r * 2 + 16, th + pad_y * 2)

    card = Image.new("RGBA", (card_w, card_h), (0, 0, 0, 0))
    cdraw = ImageDraw.Draw(card)
    cdraw.rounded_rectangle(
        [0, 0, card_w - 1, card_h - 1],
        radius=12,
        fill=(15, 23, 42, 224),
        outline=(229, 57, 53, 235),
        width=2,
    )
    if step_idx > 0:
        _draw_badge(cdraw, left_pad + badge_r, card_h // 2, str(step_idx), "#E53935", radius=badge_r)

    text_x = left_pad + (badge_r * 2 + gap if step_idx > 0 else 0) - bbox[0]
    text_y = (card_h - th) / 2 - bbox[1]
    cdraw.text((text_x, text_y), label_text, fill="#F8FAFC", font=font)

    full_overlay = Image.new("RGBA", (out_w, out_h), (0, 0, 0, 0))
    full_overlay.paste(card, (24, max(12, out_h - card_h - 24)))
    return full_overlay


def _composite_rgba(base_rgb: Image.Image, overlay_rgba: Optional[Image.Image]) -> Image.Image:
    if overlay_rgba is None:
        return base_rgb
    return Image.alpha_composite(base_rgb.convert("RGBA"), overlay_rgba).convert("RGB")


def _fit_image_to_canvas(img: Image.Image, out_w: int, out_h: int) -> Image.Image:
    """Letterbox/fit img onto an (out_w, out_h) dark-slate RGB canvas."""
    if img.size == (out_w, out_h):
        return img.convert("RGB")
    canvas = Image.new("RGB", (out_w, out_h), (15, 23, 42))
    scale = min(out_w / max(1, img.width), out_h / max(1, img.height))
    nw = max(1, int(round(img.width * scale)))
    nh = max(1, int(round(img.height * scale)))
    resized = img.convert("RGB").resize((nw, nh), Image.Resampling.LANCZOS)
    canvas.paste(resized, ((out_w - nw) // 2, (out_h - nh) // 2))
    return canvas


def _determine_output_size(project: dict, video_meta: Optional[dict]) -> tuple[int, int]:
    """Determine target even output dimensions (<=1920x1080) from video frames or steps."""
    if video_meta:
        w = int(video_meta.get("width") or 0)
        h = int(video_meta.get("height") or 0)
        if w > 0 and h > 0:
            return _fit_even_dimensions(w, h)
        for frame in video_meta.get("frames") or []:
            fpath = frame.get("path")
            if fpath and os.path.exists(fpath):
                with Image.open(fpath) as im:
                    return _fit_even_dimensions(im.width, im.height)

    for step in project.get("steps") or []:
        raw_path = step.get("raw_path")
        if raw_path and os.path.exists(raw_path):
            with Image.open(raw_path) as im:
                return _fit_even_dimensions(im.width, im.height)
    return 1280, 720


def _pick_frame_at(frames: list[dict], frame_times: list[float], target_t: float) -> Optional[str]:
    if not frames:
        return None
    idx = bisect.bisect_right(frame_times, target_t) - 1
    idx = max(0, min(len(frames) - 1, idx))
    return frames[idx].get("path")


def render_segment_preview(
    project: dict,
    video_meta: Optional[dict],
    segment: dict,
    zoom_progress: float = 1.0,
    max_size: Optional[tuple[int, int]] = None,
) -> Image.Image:
    """Render a single preview frame for a timeline segment (used by VideoEditorDialog)."""
    out_w, out_h = _determine_output_size(project, video_meta)
    steps = list(project.get("steps") or [])
    step_idx = int(segment.get("step_idx") or 0)
    step = steps[step_idx - 1] if 1 <= step_idx <= len(steps) else {}

    frames = list((video_meta or {}).get("frames") or [])
    base_frame: Optional[Image.Image] = None
    if frames:
        frame_times = [float(f.get("t", 0.0)) for f in frames]
        sample_t = (float(segment.get("start_t", 0.0)) + float(segment.get("end_t", 0.0))) / 2.0
        fpath = _pick_frame_at(frames, frame_times, sample_t)
        if fpath and os.path.exists(fpath):
            with Image.open(fpath) as im:
                base_frame = _fit_image_to_canvas(im, out_w, out_h)
        if base_frame is not None and segment.get("show_annotations", True) and step:
            blurs, vec_overlay = _build_annotation_overlay(step, out_w, out_h)
            base_frame = _apply_blurs(base_frame, blurs)
            base_frame = _composite_rgba(base_frame, vec_overlay)

    if base_frame is None:
        raw_path = step.get("raw_path") or ""
        if raw_path and os.path.exists(raw_path):
            anns = list(step.get("annotations") or []) if segment.get("show_annotations", True) else []
            rendered = render_annotated_image(raw_path, anns, crop=step.get("crop"))
            base_frame = _fit_image_to_canvas(rendered, out_w, out_h)
        else:
            base_frame = Image.new("RGB", (out_w, out_h), (15, 23, 42))

    target_zoom = max(1.0, float(segment.get("zoom", 1.0)))
    cur_zoom = 1.0 + (target_zoom - 1.0) * max(0.0, min(1.0, float(zoom_progress)))
    zoomed = _apply_zoom(
        base_frame,
        cur_zoom,
        float(segment.get("zoom_cx", 0.5)),
        float(segment.get("zoom_cy", 0.5)),
    )

    if segment.get("show_banner", True):
        banner = _build_banner_overlay(step_idx, str(segment.get("title") or step.get("title") or ""), out_w, out_h)
        zoomed = _composite_rgba(zoomed, banner)

    if max_size:
        pw, ph = max_size
        zoomed.thumbnail((max(64, pw), max(64, ph)), Image.Resampling.LANCZOS)
    return zoomed


def _export_gif_from_mp4(ffmpeg_exe: str, mp4_path: str, gif_path: str, fps: int) -> None:
    gif_fps = max(6, min(15, fps))
    os.makedirs(os.path.dirname(os.path.abspath(gif_path)), exist_ok=True)
    vf = (
        f"fps={gif_fps},scale=min(960\\,iw):-1:flags=lanczos,"
        "split[s0][s1];[s0]palettegen=max_colors=128[p];[s1][p]paletteuse=dither=bayer"
    )
    proc = subprocess.run(
        [ffmpeg_exe, "-y", "-i", mp4_path, "-vf", vf, gif_path],
        capture_output=True,
        text=True,
        timeout=180,
    )
    if proc.returncode != 0 or not os.path.exists(gif_path) or os.path.getsize(gif_path) == 0:
        raise RuntimeError(f"FFmpeg GIF export failed: {proc.stderr[-500:]}")


def render_video(
    project: dict,
    video_meta: Optional[dict],
    segments: list[dict],
    out_mp4_path: str,
    out_gif_path: Optional[str] = None,
    progress_cb: Optional[Callable[..., None]] = None,
    fps: int = 24,
) -> str:
    """Render edited segments (speed ramping, smooth zoom, annotations, banners) to MP4 (+ optional GIF)."""
    if not segments:
        segments = build_default_segments(project, video_meta)
    if not segments:
        raise ValueError("No steps or video frames available to render.")

    fps = max(1, min(60, int(fps)))
    out_w, out_h = _determine_output_size(project, video_meta)
    ffmpeg_exe = get_ffmpeg_exe()

    os.makedirs(os.path.dirname(os.path.abspath(out_mp4_path)), exist_ok=True)

    frames = list((video_meta or {}).get("frames") or [])
    frame_times = [float(f.get("t", 0.0)) for f in frames]
    steps = list(project.get("steps") or [])

    cmd = [
        ffmpeg_exe,
        "-y",
        "-f",
        "rawvideo",
        "-vcodec",
        "rawvideo",
        "-pix_fmt",
        "rgb24",
        "-s",
        f"{out_w}x{out_h}",
        "-r",
        str(fps),
        "-i",
        "-",
        "-an",
        "-c:v",
        "libx264",
        "-pix_fmt",
        "yuv420p",
        "-preset",
        "veryfast",
        "-crf",
        "20",
        "-movflags",
        "+faststart",
        out_mp4_path,
    ]

    # Count total frames upfront for progress reporting
    plan: list[tuple[dict, float, float, int]] = []
    total_out_frames = 0
    for seg in segments:
        speed = max(0.25, min(5.0, float(seg.get("speed", 1.0))))
        start_t = float(seg.get("start_t", 0.0))
        end_t = float(seg.get("end_t", start_t + 2.0))
        src_dur = max(0.25, end_t - start_t)
        out_dur = max(0.25, src_dur / speed)
        n_frames = max(1, int(round(out_dur * fps)))
        plan.append((seg, speed, out_dur, n_frames))
        total_out_frames += n_frames

    proc = subprocess.Popen(
        cmd,
        stdin=subprocess.PIPE,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
    )

    cached_path: Optional[str] = None
    cached_img: Optional[Image.Image] = None
    written_frames = 0

    try:
        assert proc.stdin is not None
        for seg_idx, (seg, speed, out_dur, n_frames) in enumerate(plan, start=1):
            step_idx = int(seg.get("step_idx") or 0)
            step = steps[step_idx - 1] if 1 <= step_idx <= len(steps) else {}
            start_t = float(seg.get("start_t", 0.0))
            target_zoom = max(1.0, min(3.5, float(seg.get("zoom", 1.0))))
            zoom_cx = float(seg.get("zoom_cx", 0.5))
            zoom_cy = float(seg.get("zoom_cy", 0.5))
            show_anns = bool(seg.get("show_annotations", True))
            show_banner = bool(seg.get("show_banner", True))

            banner_overlay = (
                _build_banner_overlay(step_idx, str(seg.get("title") or step.get("title") or ""), out_w, out_h)
                if show_banner
                else None
            )

            blurs: list[dict] = []
            vec_overlay: Optional[Image.Image] = None
            static_slide: Optional[Image.Image] = None

            if frames:
                if show_anns and step:
                    blurs, vec_overlay = _build_annotation_overlay(step, out_w, out_h)
            else:
                raw_path = step.get("raw_path") or ""
                if raw_path and os.path.exists(raw_path):
                    anns = list(step.get("annotations") or []) if show_anns else []
                    rendered = render_annotated_image(raw_path, anns, crop=step.get("crop"))
                    static_slide = _fit_image_to_canvas(rendered, out_w, out_h)
                else:
                    static_slide = Image.new("RGB", (out_w, out_h), (15, 23, 42))

            _emit_progress(
                progress_cb,
                f"Rendering segment {seg_idx}/{len(plan)}: {seg.get('title') or f'Step {step_idx}'}...",
                written_frames,
                total_out_frames,
            )

            last_frame_key: Optional[str] = None
            last_composed_base: Optional[Image.Image] = None

            for k in range(n_frames):
                local_out_t = k / fps
                if frames:
                    src_t = start_t + local_out_t * speed
                    fpath = _pick_frame_at(frames, frame_times, src_t)
                    if fpath and fpath != last_frame_key:
                        if fpath != cached_path:
                            if os.path.exists(fpath):
                                with Image.open(fpath) as im:
                                    cached_img = _fit_image_to_canvas(im, out_w, out_h)
                            else:
                                cached_img = Image.new("RGB", (out_w, out_h), (15, 23, 42))
                            cached_path = fpath
                        assert cached_img is not None
                        frame_rgb = _apply_blurs(cached_img, blurs)
                        frame_rgb = _composite_rgba(frame_rgb, vec_overlay)
                        last_composed_base = frame_rgb
                        last_frame_key = fpath
                    elif last_composed_base is None:
                        last_composed_base = Image.new("RGB", (out_w, out_h), (15, 23, 42))
                    work_img = last_composed_base
                else:
                    assert static_slide is not None
                    work_img = static_slide

                cur_zoom = _segment_zoom_at(local_out_t, out_dur, target_zoom)
                if cur_zoom > 1.001:
                    work_img = _apply_zoom(work_img, cur_zoom, zoom_cx, zoom_cy)
                if banner_overlay is not None:
                    work_img = _composite_rgba(work_img, banner_overlay)

                try:
                    proc.stdin.write(work_img.tobytes())
                except (BrokenPipeError, OSError) as write_err:
                    stderr_bytes = proc.stderr.read() if proc.stderr else b""
                    err_msg = stderr_bytes.decode("utf-8", errors="replace")[-600:]
                    raise RuntimeError(
                        f"FFmpeg pipe closed unexpectedly ({write_err}): {err_msg}"
                    ) from write_err
                written_frames += 1
                if written_frames % 12 == 0 or written_frames == total_out_frames:
                    pct = int((written_frames / max(1, total_out_frames)) * 100)
                    _emit_progress(
                        progress_cb,
                        f"Rendering segment {seg_idx}/{len(plan)} ({pct}%)...",
                        written_frames,
                        total_out_frames,
                    )

        if proc.stdin:
            proc.stdin.close()
        stderr_bytes = proc.stderr.read() if proc.stderr else b""
        ret = proc.wait(timeout=120)
        if ret != 0 or not os.path.exists(out_mp4_path) or os.path.getsize(out_mp4_path) == 0:
            err_msg = stderr_bytes.decode("utf-8", errors="replace")[-600:]
            raise RuntimeError(f"FFmpeg MP4 encoding failed (code {ret}): {err_msg}")
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass
        raise
    finally:
        for pipe in (proc.stdin, proc.stderr):
            if pipe is not None:
                try:
                    pipe.close()
                except Exception:
                    pass

    if out_gif_path:
        _emit_progress(progress_cb, "Generating animated GIF preview...", total_out_frames, total_out_frames)
        _export_gif_from_mp4(ffmpeg_exe, out_mp4_path, out_gif_path, fps=fps)

    _emit_progress(progress_cb, f"Video saved: {os.path.basename(out_mp4_path)}", total_out_frames, total_out_frames)
    return out_mp4_path
