"""macOS 'Hello'-style smooth stylus ink, glow effects, cursors, hands, shapes, stroke recognizer, and Auto-Mark."""

from __future__ import annotations

import math
import os
import re
import threading
import unicodedata
from typing import Any, Optional

import numpy as np
from PIL import Image, ImageDraw, ImageFilter

# Lazy singleton for RapidOCR so startup stays instant and headless/CI imports stay resilient.
_OCR_LOCK = threading.Lock()
_OCR_INSTANCE: Any = None
_OCR_FAILED = False


def _get_ocr():
    """Return a cached RapidOCR instance if rapidocr_onnxruntime is available, else None."""
    global _OCR_INSTANCE, _OCR_FAILED
    if _OCR_FAILED:
        return None
    if _OCR_INSTANCE is not None:
        return _OCR_INSTANCE
    with _OCR_LOCK:
        if _OCR_INSTANCE is not None:
            return _OCR_INSTANCE
        if _OCR_FAILED:
            return None
        try:
            from rapidocr_onnxruntime import RapidOCR  # type: ignore

            _OCR_INSTANCE = RapidOCR()
            return _OCR_INSTANCE
        except Exception:
            _OCR_FAILED = True
            return None


def hex_to_rgba(hex_color: str, alpha: int = 255) -> tuple[int, int, int, int]:
    """Convert a #RRGGBB color string to an RGBA tuple."""
    cleaned = str(hex_color or "").strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(c * 2 for c in cleaned)
    if len(cleaned) == 6:
        try:
            return (
                int(cleaned[0:2], 16),
                int(cleaned[2:4], 16),
                int(cleaned[4:6], 16),
                max(0, min(255, int(alpha))),
            )
        except ValueError:
            pass
    return (229, 57, 53, max(0, min(255, int(alpha))))


def _lighten_rgba(rgba: tuple[int, int, int, int], factor: float = 0.55) -> tuple[int, int, int, int]:
    r, g, b, a = rgba
    return (
        min(255, int(r + (255 - r) * factor)),
        min(255, int(g + (255 - g) * factor)),
        min(255, int(b + (255 - b) * factor)),
        a,
    )


# ---------------------------------------------------------------------------
# Smooth Curves & macOS "Hello" Stylus Ink Geometry
# ---------------------------------------------------------------------------

def smooth_polyline(points: list[tuple[float, float]], samples_per_seg: int = 8) -> list[tuple[float, float]]:
    """Interpolate a smooth Catmull-Rom spline through raw pointer points."""
    if len(points) < 2:
        return list(points)
    # Filter consecutive duplicates
    cleaned: list[tuple[float, float]] = [tuple(map(float, points[0]))]
    for pt in points[1:]:
        px, py = float(pt[0]), float(pt[1])
        if math.hypot(px - cleaned[-1][0], py - cleaned[-1][1]) >= 1.2:
            cleaned.append((px, py))
    if len(cleaned) < 2:
        return cleaned
    if len(cleaned) == 2:
        p0, p1 = cleaned
        return [
            (p0[0] + (p1[0] - p0[0]) * (i / samples_per_seg), p0[1] + (p1[1] - p0[1]) * (i / samples_per_seg))
            for i in range(samples_per_seg + 1)
        ]

    padded = [cleaned[0]] + cleaned + [cleaned[-1]]
    out: list[tuple[float, float]] = []
    for i in range(1, len(padded) - 2):
        p0, p1, p2, p3 = padded[i - 1], padded[i], padded[i + 1], padded[i + 2]
        for s in range(samples_per_seg):
            t = s / samples_per_seg
            t2 = t * t
            t3 = t2 * t
            x = 0.5 * (
                (2 * p1[0])
                + (-p0[0] + p2[0]) * t
                + (2 * p0[0] - 5 * p1[0] + 4 * p2[0] - p3[0]) * t2
                + (-p0[0] + 3 * p1[0] - 3 * p2[0] + p3[0]) * t3
            )
            y = 0.5 * (
                (2 * p1[1])
                + (-p0[1] + p2[1]) * t
                + (2 * p0[1] - 5 * p1[1] + 4 * p2[1] - p3[1]) * t2
                + (-p0[1] + 3 * p1[1] - 3 * p2[1] + p3[1]) * t3
            )
            out.append((x, y))
    out.append(cleaned[-1])
    return out


def _draw_variable_ink(
    draw: ImageDraw.ImageDraw,
    pts: list[tuple[float, float]],
    fill: tuple[int, int, int, int],
    base_width: float,
    taper: bool = True,
) -> None:
    """Draw a silky-smooth calligraphic/stylus ribbon with rounded ends and gentle velocity taper."""
    if not pts:
        return
    if len(pts) == 1:
        x, y = pts[0]
        r = max(1.5, base_width * 0.5)
        draw.ellipse([x - r, y - r, x + r, y + r], fill=fill)
        return

    n = len(pts)
    for i in range(n - 1):
        x1, y1 = pts[i]
        x2, y2 = pts[i + 1]
        t = (i + 0.5) / max(1, n - 1)
        if taper:
            # Gentle macOS "Hello" lead-in / lead-out + subtle speed thinning
            edge_taper = min(1.0, min(t * 7.0, (1.0 - t) * 7.0))
            edge_factor = 0.48 + 0.52 * edge_taper
            seg_len = math.hypot(x2 - x1, y2 - y1)
            vel_factor = max(0.74, min(1.15, 1.12 - seg_len * 0.025))
            radius = max(1.2, (base_width * 0.52) * edge_factor * vel_factor)
        else:
            radius = max(1.2, base_width * 0.5)

        steps = max(1, int(math.ceil(math.hypot(x2 - x1, y2 - y1) / max(1.0, radius * 0.45))))
        for s in range(steps + 1):
            frac = s / steps
            cx = x1 + (x2 - x1) * frac
            cy = y1 + (y2 - y1) * frac
            draw.ellipse([cx - radius, cy - radius, cx + radius, cy + radius], fill=fill)


# ---------------------------------------------------------------------------
# Colored Glow & Soft Shadow Compositor
# ---------------------------------------------------------------------------

def composite_with_glow(
    base_rgba: Image.Image,
    draw_fn,
    color: str,
    glow: bool = True,
    glow_radius: int = 10,
    shadow: bool = True,
) -> Image.Image:
    """Render a vector element onto a temp layer with optional colored Gaussian glow and soft drop shadow."""
    layer = Image.new("RGBA", base_rgba.size, (0, 0, 0, 0))
    ldraw = ImageDraw.Draw(layer)
    draw_fn(ldraw, is_glow=False)

    if shadow:
        # Subtle soft drop shadow for depth
        sh_alpha = layer.split()[3].point(lambda a: int(a * 0.32))
        shadow_layer = Image.new("RGBA", base_rgba.size, (15, 23, 42, 255))
        shadow_layer.putalpha(sh_alpha)
        shadow_shifted = Image.new("RGBA", base_rgba.size, (0, 0, 0, 0))
        shadow_shifted.paste(shadow_layer, (2, 3))
        shadow_shifted = shadow_shifted.filter(ImageFilter.GaussianBlur(radius=4))
        base_rgba = Image.alpha_composite(base_rgba, shadow_shifted)

    if glow:
        glow_layer = Image.new("RGBA", base_rgba.size, (0, 0, 0, 0))
        gdraw = ImageDraw.Draw(glow_layer)
        draw_fn(gdraw, is_glow=True)
        outer = glow_layer.filter(ImageFilter.GaussianBlur(radius=max(4, glow_radius)))
        inner = glow_layer.filter(ImageFilter.GaussianBlur(radius=max(2, glow_radius // 3)))
        base_rgba = Image.alpha_composite(base_rgba, outer)
        base_rgba = Image.alpha_composite(base_rgba, inner)

    return Image.alpha_composite(base_rgba, layer)


# ---------------------------------------------------------------------------
# Vector Shape, Cursor, Hand & Stylus Renderers
# ---------------------------------------------------------------------------

def draw_circle_annotation(overlay: Image.Image, ann: dict, draw_badge_fn) -> Image.Image:
    """Draw a smooth highlight circle/ellipse with optional colored glow and badge."""
    x1, x2 = sorted((int(ann["x1"]), int(ann["x2"])))
    y1, y2 = sorted((int(ann["y1"]), int(ann["y2"])))
    color = str(ann.get("color", "#E53935"))
    width = max(2, int(ann.get("width", 4)))
    glow = bool(ann.get("glow", True))

    def _draw(d: ImageDraw.ImageDraw, is_glow: bool) -> None:
        if is_glow:
            d.ellipse([x1, y1, x2, y2], outline=hex_to_rgba(color, 195), width=width + 6)
        else:
            d.ellipse([x1 - 1, y1 - 1, x2 + 1, y2 + 1], outline=(255, 255, 255, 225), width=width + 2)
            d.ellipse([x1, y1, x2, y2], fill=hex_to_rgba(color, 26), outline=color, width=width)

    out = composite_with_glow(overlay, _draw, color, glow=glow, glow_radius=10, shadow=False)
    if ann.get("label"):
        odraw = ImageDraw.Draw(out)
        draw_badge_fn(odraw, max(18, x1 + 4), max(18, y1 + 4), str(ann["label"]), color, radius=15)
    return out


def _shape_polygon(shape: str, x1: int, y1: int, x2: int, y2: int) -> list[tuple[float, float]]:
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    rx, ry = max(6.0, (x2 - x1) / 2.0), max(6.0, (y2 - y1) / 2.0)
    if shape == "triangle":
        return [(cx, float(y1)), (float(x2), float(y2)), (float(x1), float(y2))]
    if shape == "diamond":
        return [(cx, float(y1)), (float(x2), cy), (cx, float(y2)), (float(x1), cy)]
    if shape == "star":
        pts: list[tuple[float, float]] = []
        for i in range(10):
            ang = -math.pi / 2 + i * (math.pi / 5)
            r_x = rx if i % 2 == 0 else rx * 0.44
            r_y = ry if i % 2 == 0 else ry * 0.44
            pts.append((cx + r_x * math.cos(ang), cy + r_y * math.sin(ang)))
        return pts
    return []


def draw_shape_annotation(overlay: Image.Image, ann: dict, draw_badge_fn) -> Image.Image:
    """Draw smooth shapes (rounded_box, triangle, diamond, star, check, cross, line, pill)."""
    shape = str(ann.get("shape", "rounded_box")).lower()
    raw_x1, raw_y1 = int(ann["x1"]), int(ann["y1"])
    raw_x2, raw_y2 = int(ann["x2"]), int(ann["y2"])
    x1, x2 = sorted((raw_x1, raw_x2))
    y1, y2 = sorted((raw_y1, raw_y2))
    color = str(ann.get("color", "#E53935"))
    width = max(2, int(ann.get("width", 4)))
    glow = bool(ann.get("glow", True))

    def _draw(d: ImageDraw.ImageDraw, is_glow: bool) -> None:
        stroke_col = hex_to_rgba(color, 195) if is_glow else color
        w_eff = width + 6 if is_glow else width
        if shape in ("rounded_box", "pill"):
            rad = min(22, max(8, min(x2 - x1, y2 - y1) // 4)) if shape == "rounded_box" else max(12, min(x2 - x1, y2 - y1) // 2)
            if not is_glow:
                d.rounded_rectangle([x1 - 1, y1 - 1, x2 + 1, y2 + 1], radius=rad, outline=(255, 255, 255, 225), width=width + 2)
                d.rounded_rectangle([x1, y1, x2, y2], radius=rad, fill=hex_to_rgba(color, 28), outline=color, width=width)
            else:
                d.rounded_rectangle([x1, y1, x2, y2], radius=rad, outline=stroke_col, width=w_eff)
        elif shape == "line":
            if not is_glow:
                d.line([(raw_x1, raw_y1), (raw_x2, raw_y2)], fill=(255, 255, 255, 210), width=width + 3)
                _draw_variable_ink(d, smooth_polyline([(raw_x1, raw_y1), (raw_x2, raw_y2)], 8), hex_to_rgba(color, 255), width, taper=False)
            else:
                _draw_variable_ink(d, smooth_polyline([(raw_x1, raw_y1), (raw_x2, raw_y2)], 8), stroke_col, w_eff, taper=False)
        elif shape == "check":
            w_box = max(24, x2 - x1)
            h_box = max(24, y2 - y1)
            p1 = (x1 + 0.14 * w_box, y1 + 0.54 * h_box)
            p2 = (x1 + 0.40 * w_box, y1 + 0.82 * h_box)
            p3 = (x1 + 0.88 * w_box, y1 + 0.18 * h_box)
            pts = smooth_polyline([p1, p2, p2, p3], samples_per_seg=6)
            if not is_glow:
                _draw_variable_ink(d, pts, (255, 255, 255, 235), width + 3, taper=True)
                _draw_variable_ink(d, pts, hex_to_rgba(color, 255), width + 1, taper=True)
            else:
                _draw_variable_ink(d, pts, stroke_col, w_eff + 1, taper=True)
        elif shape == "cross":
            pad = 4
            s1 = smooth_polyline([(x1 + pad, y1 + pad), (x2 - pad, y2 - pad)], 6)
            s2 = smooth_polyline([(x2 - pad, y1 + pad), (x1 + pad, y2 - pad)], 6)
            for seg in (s1, s2):
                if not is_glow:
                    _draw_variable_ink(d, seg, (255, 255, 255, 235), width + 3, taper=True)
                    _draw_variable_ink(d, seg, hex_to_rgba(color, 255), width + 1, taper=True)
                else:
                    _draw_variable_ink(d, seg, stroke_col, w_eff + 1, taper=True)
        else:
            pts = _shape_polygon(shape, x1, y1, x2, y2)
            if pts:
                if not is_glow:
                    d.polygon(pts, fill=hex_to_rgba(color, 28), outline=(255, 255, 255, 230), width=width + 2)
                    d.polygon(pts, outline=color, width=width)
                else:
                    d.polygon(pts, outline=stroke_col, width=w_eff)

    out = composite_with_glow(overlay, _draw, color, glow=glow, glow_radius=10, shadow=True)
    if ann.get("label"):
        odraw = ImageDraw.Draw(out)
        draw_badge_fn(odraw, max(18, x1), max(18, y1), str(ann["label"]), color, radius=15)
    return out


def draw_cursor_annotation(overlay: Image.Image, ann: dict) -> Image.Image:
    """Draw a crisp macOS-style vector pointer cursor with glowing click ring at tip."""
    tx, ty = float(ann["x"]), float(ann["y"])
    scale = max(0.7, min(2.4, float(ann.get("scale", 1.15))))
    color = str(ann.get("color", "#E53935"))
    glow = bool(ann.get("glow", True))

    # macOS pointer polygon anchored at tip (0, 0)
    poly_rel = [
        (0.0, 0.0),
        (0.0, 30.0),
        (7.5, 23.0),
        (13.0, 35.0),
        (17.5, 33.0),
        (12.0, 21.0),
        (22.0, 20.5),
    ]
    pts = [(tx + dx * scale, ty + dy * scale) for dx, dy in poly_rel]

    def _draw(d: ImageDraw.ImageDraw, is_glow: bool) -> None:
        ring_r = int(16 * scale)
        if is_glow:
            d.ellipse([tx - ring_r, ty - ring_r, tx + ring_r, ty + ring_r], outline=hex_to_rgba(color, 210), width=6)
            d.polygon(pts, fill=hex_to_rgba(color, 130), outline=hex_to_rgba(color, 180), width=4)
        else:
            d.ellipse(
                [tx - ring_r, ty - ring_r, tx + ring_r, ty + ring_r],
                fill=hex_to_rgba(color, 34),
                outline=color,
                width=2,
            )
            d.polygon(pts, fill=(15, 23, 42, 255), outline=(255, 255, 255, 255), width=max(2, int(2.4 * scale)))

    return composite_with_glow(overlay, _draw, color, glow=glow, glow_radius=10, shadow=True)


def draw_hand_annotation(overlay: Image.Image, ann: dict) -> Image.Image:
    """Draw a crisp macOS-style pointing hand cursor anchored at fingertip (x, y)."""
    tx, ty = float(ann["x"]), float(ann["y"])
    scale = max(0.7, min(2.4, float(ann.get("scale", 1.15))))
    color = str(ann.get("color", "#E53935"))
    glow = bool(ann.get("glow", True))

    # Clean vector pointing hand silhouette anchored at index fingertip (0, 0)
    hand_rel = [
        (0.0, 0.0),
        (-3.5, 3.5),
        (-3.5, 19.0),
        (-9.0, 14.5),
        (-13.0, 17.0),
        (-13.0, 21.5),
        (-3.5, 32.0),
        (-1.5, 38.0),
        (15.5, 38.0),
        (18.5, 31.0),
        (19.5, 21.0),
        (16.5, 18.0),
        (13.5, 18.5),
        (12.5, 15.5),
        (9.5, 15.0),
        (8.0, 16.0),
        (7.0, 14.0),
        (4.0, 13.5),
        (4.0, 3.5),
    ]
    pts = [(tx + dx * scale, ty + dy * scale) for dx, dy in hand_rel]

    def _draw(d: ImageDraw.ImageDraw, is_glow: bool) -> None:
        ring_r = int(14 * scale)
        if is_glow:
            d.ellipse([tx - ring_r, ty - ring_r, tx + ring_r, ty + ring_r], outline=hex_to_rgba(color, 215), width=6)
            d.polygon(pts, fill=hex_to_rgba(color, 110), outline=hex_to_rgba(color, 180), width=4)
        else:
            d.ellipse(
                [tx - ring_r, ty - ring_r, tx + ring_r, ty + ring_r],
                fill=hex_to_rgba(color, 36),
                outline=color,
                width=2,
            )
            d.polygon(pts, fill=(255, 255, 255, 255), outline=(15, 23, 42, 255), width=max(2, int(2.2 * scale)))
            # Subtle inner finger crease lines
            for fx in (5.0, 9.5, 14.0):
                d.line(
                    [(tx + fx * scale, ty + 18.0 * scale), (tx + fx * scale, ty + 27.0 * scale)],
                    fill=(100, 116, 139, 180),
                    width=max(1, int(1.4 * scale)),
                )

    return composite_with_glow(overlay, _draw, color, glow=glow, glow_radius=10, shadow=True)


def draw_stylus_annotation(overlay: Image.Image, ann: dict) -> Image.Image:
    """Draw a macOS 'Hello'-style silky smoothed & tapered stylus stroke with optional glow."""
    raw_pts = ann.get("points") or []
    if not raw_pts:
        return overlay
    pts = smooth_polyline([(float(p[0]), float(p[1])) for p in raw_pts], samples_per_seg=8)
    color = str(ann.get("color", "#E53935"))
    width = max(2.0, float(ann.get("width", 5)))
    glow = bool(ann.get("glow", True))

    def _draw(d: ImageDraw.ImageDraw, is_glow: bool) -> None:
        if is_glow:
            _draw_variable_ink(d, pts, hex_to_rgba(color, 175), width + 9.0, taper=True)
        else:
            _draw_variable_ink(d, pts, hex_to_rgba(color, 245), width, taper=True)
            # Subtle specular highlight core like glossy macOS Hello ink
            _draw_variable_ink(d, pts, _lighten_rgba(hex_to_rgba(color, 135), 0.52), max(1.2, width * 0.36), taper=True)

    return composite_with_glow(overlay, _draw, color, glow=glow, glow_radius=11, shadow=True)


def render_stylus_overlay(overlay: Image.Image, ann: dict, draw_badge_fn) -> Optional[Image.Image]:
    """Render any stylus-engine annotation type onto overlay; returns new RGBA Image or None if unhandled."""
    atype = ann.get("type")
    if atype == "circle":
        return draw_circle_annotation(overlay, ann, draw_badge_fn)
    if atype == "shape":
        return draw_shape_annotation(overlay, ann, draw_badge_fn)
    if atype == "cursor":
        return draw_cursor_annotation(overlay, ann)
    if atype == "hand":
        return draw_hand_annotation(overlay, ann)
    if atype == "stylus":
        return draw_stylus_annotation(overlay, ann)
    return None


# ---------------------------------------------------------------------------
# Smart Stroke Recognizer: Pen Strokes -> Shapes / Symbols / Text
# ---------------------------------------------------------------------------

def _rdp(points: list[tuple[float, float]], eps: float) -> list[tuple[float, float]]:
    """Ramer-Douglas-Peucker polyline simplification."""
    if len(points) < 3:
        return points
    x1, y1 = points[0]
    x2, y2 = points[-1]
    dx, dy = x2 - x1, y2 - y1
    denom = math.hypot(dx, dy)
    max_d = -1.0
    idx = 0
    for i in range(1, len(points) - 1):
        px, py = points[i]
        if denom < 1e-6:
            d = math.hypot(px - x1, py - y1)
        else:
            d = abs(dy * px - dx * py + x2 * y1 - y2 * x1) / denom
        if d > max_d:
            max_d = d
            idx = i
    if max_d > eps:
        left = _rdp(points[: idx + 1], eps)
        right = _rdp(points[idx:], eps)
        return left[:-1] + right
    return [points[0], points[-1]]


def _path_length(pts: list[tuple[float, float]]) -> float:
    return sum(math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1]) for i in range(len(pts) - 1))


def _bbox(pts: list[tuple[float, float]]) -> tuple[float, float, float, float]:
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    return min(xs), min(ys), max(xs), max(ys)


def _segments_intersect(a1, a2, b1, b2) -> bool:
    def _ccw(p1, p2, p3):
        return (p3[1] - p1[1]) * (p2[0] - p1[0]) > (p2[1] - p1[1]) * (p3[0] - p1[0])

    return (_ccw(a1, b1, b2) != _ccw(a2, b1, b2)) and (_ccw(a1, a2, b1) != _ccw(a1, a2, b2))


def recognize_single_stroke(
    points: list[tuple[float, float]],
    color: str = "#E53935",
    width: int = 4,
    glow: bool = True,
) -> Optional[dict]:
    """Recognize a single drawn stroke as a clean geometric shape or symbol, or return None if ambiguous/text."""
    if len(points) < 4:
        return None
    pts = [(float(p[0]), float(p[1])) for p in points]
    x1, y1, x2, y2 = _bbox(pts)
    bw, bh = x2 - x1, y2 - y1
    diag = math.hypot(bw, bh)
    total_len = _path_length(pts)
    if diag < 22 or total_len < 24:
        return None

    end_gap = math.hypot(pts[-1][0] - pts[0][0], pts[-1][1] - pts[0][1])
    closed = end_gap <= max(26.0, diag * 0.28) and total_len >= diag * 1.9

    # 1. Closed shapes (Circle / Ellipse, Rounded Box, Diamond, Triangle, Star)
    if closed and bw >= 18 and bh >= 18:
        cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
        rx, ry = max(1.0, bw / 2.0), max(1.0, bh / 2.0)

        # Check ellipse radial consistency
        ell_errs = [abs(math.hypot((px - cx) / rx, (py - cy) / ry) - 1.0) for px, py in pts]
        mean_ell_err = sum(ell_errs) / len(ell_errs)

        # Check rectangle edge distance
        rect_errs = [
            min(abs(px - x1) / rx, abs(px - x2) / rx, abs(py - y1) / ry, abs(py - y2) / ry)
            for px, py in pts
        ]
        mean_rect_err = sum(rect_errs) / len(rect_errs)

        simp = _rdp(pts, max(6.0, diag * 0.06))
        if len(simp) >= 2 and math.hypot(simp[-1][0] - simp[0][0], simp[-1][1] - simp[0][1]) < max(14.0, diag * 0.2):
            simp = simp[:-1]
        n_verts = len(simp)

        # Star detection: 8..12 alternating radial vertices
        if 7 <= n_verts <= 13:
            radii = [math.hypot((vx - cx) / rx, (vy - cy) / ry) for vx, vy in simp]
            if max(radii) - min(radii) > 0.35 and mean_ell_err > 0.19:
                return {
                    "type": "shape",
                    "shape": "star",
                    "x1": int(round(x1)),
                    "y1": int(round(y1)),
                    "x2": int(round(x2)),
                    "y2": int(round(y2)),
                    "color": color,
                    "width": width,
                    "glow": glow,
                }

        # Triangle detection (3 clear corners)
        if n_verts == 3 and mean_ell_err > 0.14:
            return {
                "type": "shape",
                "shape": "triangle",
                "x1": int(round(x1)),
                "y1": int(round(y1)),
                "x2": int(round(x2)),
                "y2": int(round(y2)),
                "color": color,
                "width": width,
                "glow": glow,
            }

        # Diamond vs Rectangle vs Circle
        if mean_rect_err < mean_ell_err * 0.85 and mean_rect_err < 0.18 and n_verts in (4, 5):
            return {
                "type": "shape",
                "shape": "rounded_box",
                "x1": int(round(x1)),
                "y1": int(round(y1)),
                "x2": int(round(x2)),
                "y2": int(round(y2)),
                "color": color,
                "width": width,
                "glow": glow,
            }

        if n_verts == 4 and mean_ell_err > 0.13 and mean_rect_err > 0.16:
            # Check diamond vertices near midpoints of bounding box edges
            mid_hits = sum(
                1
                for vx, vy in simp
                if min(abs(vx - cx) / rx, abs(vy - cy) / ry) < 0.28
            )
            if mid_hits >= 3:
                return {
                    "type": "shape",
                    "shape": "diamond",
                    "x1": int(round(x1)),
                    "y1": int(round(y1)),
                    "x2": int(round(x2)),
                    "y2": int(round(y2)),
                    "color": color,
                    "width": width,
                    "glow": glow,
                }

        if mean_ell_err < 0.24:
            return {
                "type": "circle",
                "x1": int(round(x1)),
                "y1": int(round(y1)),
                "x2": int(round(x2)),
                "y2": int(round(y2)),
                "color": color,
                "width": width,
                "glow": glow,
            }

    # 2. Checkmark detection (single open V-like stroke going down-right then up-right)
    simp_open = _rdp(pts, max(5.0, diag * 0.05))
    if not closed and len(simp_open) == 3:
        p0, p1, p2 = simp_open
        if p1[1] > p0[1] and p1[1] > p2[1] and p1[0] > p0[0] and p2[0] > p1[0]:
            leg1 = math.hypot(p1[0] - p0[0], p1[1] - p0[1])
            leg2 = math.hypot(p2[0] - p1[0], p2[1] - p1[1])
            if leg2 > leg1 * 1.15 and leg1 > diag * 0.22:
                return {
                    "type": "shape",
                    "shape": "check",
                    "x1": int(round(x1)),
                    "y1": int(round(y1)),
                    "x2": int(round(x2)),
                    "y2": int(round(y2)),
                    "color": color,
                    "width": width,
                    "glow": glow,
                }

    # 3. Arrow with drawn arrowhead hook at the end (e.g., shaft + flick back)
    if not closed and 3 <= len(simp_open) <= 4 and total_len > 36:
        shaft_len = math.hypot(simp_open[1][0] - simp_open[0][0], simp_open[1][1] - simp_open[0][1])
        tail_len = _path_length(simp_open[1:])
        if shaft_len > total_len * 0.52 and tail_len < shaft_len * 0.65:
            # Verify sharp turn back at simp_open[1]
            v1 = (simp_open[1][0] - simp_open[0][0], simp_open[1][1] - simp_open[0][1])
            v2 = (simp_open[2][0] - simp_open[1][0], simp_open[2][1] - simp_open[1][1])
            dot = v1[0] * v2[0] + v1[1] * v2[1]
            if dot < 0:
                return {
                    "type": "arrow",
                    "x1": int(round(simp_open[0][0])),
                    "y1": int(round(simp_open[0][1])),
                    "x2": int(round(simp_open[1][0])),
                    "y2": int(round(simp_open[1][1])),
                    "color": color,
                    "width": width,
                    "glow": glow,
                }

    # 4. Very straight line (long horizontal underline or straight pointer)
    if not closed and len(simp_open) == 2 and end_gap >= total_len * 0.92 and end_gap > 55:
        if abs(pts[-1][1] - pts[0][1]) < max(16.0, end_gap * 0.16):
            return {
                "type": "shape",
                "shape": "line",
                "x1": int(round(pts[0][0])),
                "y1": int(round(pts[0][1])),
                "x2": int(round(pts[-1][0])),
                "y2": int(round(pts[-1][1])),
                "color": color,
                "width": width,
                "glow": glow,
            }

    return None


def recognize_stroke_group(
    strokes: list[list[tuple[float, float]]],
    color: str = "#E53935",
    width: int = 4,
    glow: bool = True,
) -> Optional[dict]:
    """Recognize a batch of consecutive pen strokes as Cross (X), Arrow, or handwritten Text callout."""
    if not strokes:
        return None
    all_pts = [pt for st in strokes for pt in st]
    if len(all_pts) < 4:
        return None
    x1, y1, x2, y2 = _bbox(all_pts)
    bw, bh = x2 - x1, y2 - y1
    if max(bw, bh) < 16:
        return None

    # 1. Check 2-stroke Cross (X) or 2-stroke Arrow (shaft + V head)
    if len(strokes) == 2:
        s1, s2 = strokes[0], strokes[1]
        l1, l2 = _path_length(s1), _path_length(s2)
        d1 = math.hypot(s1[-1][0] - s1[0][0], s1[-1][1] - s1[0][1])
        d2 = math.hypot(s2[-1][0] - s2[0][0], s2[-1][1] - s2[0][1])
        if l1 > 20 and l2 > 20:
            # Crossing diagonals -> Cross (X)
            if d1 > l1 * 0.78 and d2 > l2 * 0.78 and _segments_intersect(s1[0], s1[-1], s2[0], s2[-1]):
                v1 = (s1[-1][0] - s1[0][0], s1[-1][1] - s1[0][1])
                v2 = (s2[-1][0] - s2[0][0], s2[-1][1] - s2[0][1])
                cos_ang = abs((v1[0] * v2[0] + v1[1] * v2[1]) / max(1e-6, math.hypot(*v1) * math.hypot(*v2)))
                if cos_ang < 0.65:
                    return {
                        "type": "shape",
                        "shape": "cross",
                        "x1": int(round(x1)),
                        "y1": int(round(y1)),
                        "x2": int(round(x2)),
                        "y2": int(round(y2)),
                        "color": color,
                        "width": width,
                        "glow": glow,
                    }

            # Shaft + V-head -> Arrow
            simp2 = _rdp(s2, max(4.0, d2 * 0.08))
            if d1 > l1 * 0.82 and len(simp2) == 3:
                tip_dist = min(
                    math.hypot(simp2[1][0] - s1[-1][0], simp2[1][1] - s1[-1][1]),
                    math.hypot(simp2[1][0] - s1[0][0], simp2[1][1] - s1[0][1]),
                )
                if tip_dist < max(28.0, d1 * 0.35):
                    at_end = math.hypot(simp2[1][0] - s1[-1][0], simp2[1][1] - s1[-1][1]) <= math.hypot(
                        simp2[1][0] - s1[0][0], simp2[1][1] - s1[0][1]
                    )
                    start_pt = s1[0] if at_end else s1[-1]
                    end_pt = s1[-1] if at_end else s1[0]
                    return {
                        "type": "arrow",
                        "x1": int(round(start_pt[0])),
                        "y1": int(round(start_pt[1])),
                        "x2": int(round(end_pt[0])),
                        "y2": int(round(end_pt[1])),
                        "color": color,
                        "width": width,
                        "glow": glow,
                    }

    # 2. Single-stroke shape check if len == 1
    if len(strokes) == 1:
        shape_ann = recognize_single_stroke(strokes[0], color=color, width=width, glow=glow)
        if shape_ann is not None:
            return shape_ann

    # 3. Handwriting -> Text via RapidOCR text_recognizer on cleanly rendered strokes
    text = recognize_handwriting_text(strokes)
    if text:
        return {
            "type": "callout",
            "x": int(round(x1)),
            "y": int(round(y1)),
            "text": text,
            "color": color,
            "glow": glow,
            "style": "hello",
        }

    return None


def recognize_handwriting_text(strokes: list[list[tuple[float, float]]]) -> Optional[str]:
    """Render handwritten strokes cleanly and run RapidOCR text_recognizer to convert to text."""
    ocr = _get_ocr()
    if ocr is None or not strokes:
        return None
    all_pts = [pt for st in strokes for pt in st]
    if len(all_pts) < 4:
        return None
    x1, y1, x2, y2 = _bbox(all_pts)
    bw, bh = max(12.0, x2 - x1), max(12.0, y2 - y1)

    pad = max(12.0, bh * 0.28)
    src_w = int(math.ceil(bw + 2 * pad))
    src_h = int(math.ceil(bh + 2 * pad))
    canvas = Image.new("RGB", (src_w, src_h), (255, 255, 255))
    draw = ImageDraw.Draw(canvas)
    stroke_w = max(4, int(round(bh * 0.065)))

    for st in strokes:
        shifted = [(float(px) - x1 + pad, float(py) - y1 + pad) for px, py in st]
        smoothed = smooth_polyline(shifted, samples_per_seg=6)
        if len(smoothed) >= 2:
            draw.line(smoothed, fill=(0, 0, 0), width=stroke_w, joint="curve")
        elif smoothed:
            sx, sy = smoothed[0]
            draw.ellipse([sx - stroke_w / 2, sy - stroke_w / 2, sx + stroke_w / 2, sy + stroke_w / 2], fill=(0, 0, 0))

    target_h = 48
    scale = target_h / max(1, src_h)
    target_w = max(32, min(960, int(round(src_w * scale))))
    resized = canvas.resize((target_w, target_h), Image.Resampling.LANCZOS)

    try:
        rec_res, _ = ocr.text_recognizer([np.array(resized)])
    except Exception:
        return None
    if not rec_res:
        return None

    candidate, score = rec_res[0]
    cleaned = unicodedata.normalize("NFKC", str(candidate or ""))
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if float(score) < 0.35 or not cleaned:
        return None
    # Reject punctuation-only noise unless it's a meaningful symbol
    if not any(ch.isalnum() for ch in cleaned) and cleaned not in ("?", "!", "+", "->", "<-"):
        return None
    return cleaned


# ---------------------------------------------------------------------------
# Auto-Detect UI Controls & Auto-Mark Screenshot
# ---------------------------------------------------------------------------

def _iou(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> float:
    ix1, iy1 = max(a[0], b[0]), max(a[1], b[1])
    ix2, iy2 = min(a[2], b[2]), min(a[3], b[3])
    inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
    if inter <= 0:
        return 0.0
    area_a = max(1, (a[2] - a[0]) * (a[3] - a[1]))
    area_b = max(1, (b[2] - b[0]) * (b[3] - b[1]))
    return inter / float(area_a + area_b - inter)


def _detect_ui_boxes_numpy(img: Image.Image) -> list[tuple[int, int, int, int, str]]:
    """Pure-numpy high-contrast UI region fallback when RapidOCR is unavailable."""
    gray = np.asarray(img.convert("L"), dtype=np.int16)
    h, w = gray.shape
    gx = np.abs(np.diff(gray, axis=1, prepend=gray[:, :1]))
    gy = np.abs(np.diff(gray, axis=0, prepend=gray[:1, :]))
    edges = (gx + gy) > 42

    cell = 16
    gh, gw = h // cell, w // cell
    if gh < 2 or gw < 2:
        return []
    grid = edges[: gh * cell, : gw * cell].reshape(gh, cell, gw, cell).mean(axis=(1, 3)) > 0.14

    visited = np.zeros_like(grid, dtype=bool)
    boxes: list[tuple[int, int, int, int, str]] = []
    for r in range(gh):
        for c in range(gw):
            if not grid[r, c] or visited[r, c]:
                continue
            stack = [(r, c)]
            visited[r, c] = True
            r0 = r1 = r
            c0 = c1 = c
            cnt = 0
            while stack:
                cr, cc = stack.pop()
                cnt += 1
                r0, r1 = min(r0, cr), max(r1, cr)
                c0, c1 = min(c0, cc), max(c1, cc)
                for dr, dc in ((-1, 0), (1, 0), (0, -1), (0, 1), (-1, -1), (1, 1)):
                    nr, nc = cr + dr, cc + dc
                    if 0 <= nr < gh and 0 <= nc < gw and grid[nr, nc] and not visited[nr, nc]:
                        visited[nr, nc] = True
                        stack.append((nr, nc))
            bx1, by1 = max(0, c0 * cell - 4), max(0, r0 * cell - 4)
            bx2, by2 = min(w, (c1 + 1) * cell + 4), min(h, (r1 + 1) * cell + 4)
            bw, bh = bx2 - bx1, by2 - by1
            if 44 <= bw <= w * 0.45 and 22 <= bh <= h * 0.18 and cnt >= 2:
                boxes.append((bx1, by1, bx2, by2, "UI Element"))
    return boxes


def auto_detect_and_mark(
    raw_path: str,
    existing_annotations: Optional[list[dict]] = None,
    crop: Optional[list[int]] = None,
    color: str = "#E53935",
    max_marks: int = 5,
    glow: bool = True,
) -> list[dict]:
    """Detect interactive UI elements/labels on a screenshot and return clean auto-mark annotations."""
    if not raw_path or not os.path.exists(raw_path):
        return []

    with Image.open(raw_path) as src:
        img = src.convert("RGB")

    ox, oy = 0, 0
    if crop and len(crop) == 4:
        cx1, cx2 = sorted((int(crop[0]), int(crop[2])))
        cy1, cy2 = sorted((int(crop[1]), int(crop[3])))
        cx1, cy1 = max(0, cx1), max(0, cy1)
        cx2, cy2 = min(img.width, cx2), min(img.height, cy2)
        if cx2 - cx1 > 20 and cy2 - cy1 > 20:
            img = img.crop((cx1, cy1, cx2, cy2))
            ox, oy = cx1, cy1

    w, h = img.size
    candidates: list[tuple[float, int, int, int, int, str]] = []

    ocr = _get_ocr()
    if ocr is not None:
        try:
            res, _ = ocr(np.array(img))
        except Exception:
            res = None
        for item in res or []:
            poly, text, conf = item
            txt = str(text or "").strip()
            c_score = float(conf or 0.0)
            if not txt or c_score < 0.62:
                continue
            xs = [float(pt[0]) for pt in poly]
            ys = [float(pt[1]) for pt in poly]
            bx1, by1, bx2, by2 = int(min(xs)) - 8, int(min(ys)) - 5, int(max(xs)) + 8, int(max(ys)) + 5
            bx1, by1 = max(2, bx1), max(2, by1)
            bx2, by2 = min(w - 2, bx2), min(h - 2, by2)
            bw, bh = bx2 - bx1, by2 - by1
            if bw < 28 or bh < 16 or bw > w * 0.55 or bh > h * 0.16:
                continue
            # Prefer crisp action labels / buttons / search bars over tiny timestamps or status numbers
            is_action = len(txt) >= 3 and any(ch.isalpha() for ch in txt)
            rank = c_score + (0.35 if is_action else 0.0) + min(0.25, bw / 400.0)
            candidates.append((rank, bx1, by1, bx2, by2, txt))

    if not candidates:
        for bx1, by1, bx2, by2, lbl in _detect_ui_boxes_numpy(img):
            candidates.append((0.7, bx1, by1, bx2, by2, lbl))

    if not candidates:
        return []

    # Check if there is an existing click / focus anchor to boost nearby controls
    anchor_pt: Optional[tuple[float, float]] = None
    existing_boxes: list[tuple[int, int, int, int]] = []
    start_num = 1
    for ann in existing_annotations or []:
        if ann.get("label"):
            start_num += 1
        if "x" in ann and "y" in ann and anchor_pt is None:
            anchor_pt = (float(ann["x"]) - ox, float(ann["y"]) - oy)
        if "x1" in ann and "x2" in ann and "y1" in ann and "y2" in ann:
            ax1, ax2 = sorted((int(ann["x1"]) - ox, int(ann["x2"]) - ox))
            ay1, ay2 = sorted((int(ann["y1"]) - oy, int(ann["y2"]) - oy))
            existing_boxes.append((ax1, ay1, ax2, ay2))

    scored: list[tuple[float, tuple[int, int, int, int], str]] = []
    for base_score, bx1, by1, bx2, by2, txt in candidates:
        box = (bx1, by1, bx2, by2)
        if any(_iou(box, eb) > 0.45 for eb in existing_boxes):
            continue
        score = base_score
        if anchor_pt is not None:
            cx, cy = (bx1 + bx2) / 2.0, (by1 + by2) / 2.0
            dist = math.hypot(cx - anchor_pt[0], cy - anchor_pt[1])
            score += max(0.0, 0.8 - dist / max(240.0, math.hypot(w, h) * 0.35))
        scored.append((score, box, txt))

    scored.sort(key=lambda item: item[0], reverse=True)

    chosen: list[tuple[int, int, int, int]] = []
    marks: list[dict] = []
    palette_cycle = [color, "#2563EB", "#16A34A", "#FF5722", "#8B5CF6"]

    for idx_offset, (_sc, box, _txt) in enumerate(scored):
        if any(_iou(box, prev) > 0.25 for prev in chosen):
            continue
        chosen.append(box)
        bx1, by1, bx2, by2 = box
        mark_color = palette_cycle[len(marks) % len(palette_cycle)] if len(marks) > 0 else color
        marks.append(
            {
                "type": "shape",
                "shape": "rounded_box",
                "x1": bx1 + ox,
                "y1": by1 + oy,
                "x2": bx2 + ox,
                "y2": by2 + oy,
                "color": mark_color,
                "width": 4,
                "glow": glow,
                "label": str(start_num + len(marks)),
                "auto_marked": True,
            }
        )
        if len(marks) >= max_marks:
            break

    # Place a pointing hand right on the highest-priority detected control if no hand/cursor exists yet
    if marks and not any(a.get("type") in ("hand", "cursor") for a in (existing_annotations or [])):
        top = marks[0]
        marks.append(
            {
                "type": "hand",
                "x": int(top["x2"]) - 10,
                "y": int(top["y2"]) - 4,
                "color": color,
                "scale": 1.05,
                "glow": glow,
                "auto_marked": True,
            }
        )

    return marks
