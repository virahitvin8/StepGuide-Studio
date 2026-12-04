"""Universal cross-platform exporter for StepGuide Studio (DOCX, PDF, HTML, PPTX, Markdown, and Step Images)."""

from __future__ import annotations

import base64
import html
import importlib
import io
import os
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from typing import Callable, Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from fpdf import FPDF
from fpdf.enums import MethodReturnValue
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor as PptxRGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches as PptxInches, Pt as PptxPt

from capture import render_annotated_image


def _ensure_frozen_office_template_dirs() -> None:
    """Ensure frozen PyInstaller bundles have on-disk dirs for python-docx/pptx '..' template paths."""
    if not getattr(sys, "frozen", False):
        return
    for mod_name in ("docx.parts", "pptx.oxml", "pptx.shapes"):
        try:
            mod = importlib.import_module(mod_name)
            mod_file = getattr(mod, "__file__", None)
            if mod_file:
                os.makedirs(os.path.dirname(os.path.abspath(mod_file)), exist_ok=True)
        except Exception:
            pass


_ensure_frozen_office_template_dirs()


NAVY_HEX = "1E293B"
RED_HEX = "DC2626"
CARD_GREY_HEX = "F1F5F9"
PAGE_GREY_HEX = "E2E8F0"
LIGHT_AMBER_HEX = "FFF7ED"
TIP_BG_HEX = "E0E7FF"
BORDER_HEX = "CBD5E1"

DEFAULT_GUIDE_TITLE = "Untitled Guide"


def _hex_to_rgb(hex_str: str) -> tuple[int, int, int]:
    clean = hex_str.lstrip("#")
    return (int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def _office_font_name() -> str:
    """Return a clean sans-serif font widely available on the current OS and Office suites."""
    if sys.platform == "win32":
        return "Segoe UI"
    if sys.platform == "darwin":
        return "Arial"
    return "DejaVu Sans"


def _theme_palette(theme: str) -> dict[str, str]:
    """Return consistent color tokens for 'grey' (default) or 'white' theme."""
    grey = (theme or "grey").lower() == "grey"
    return {
        "is_grey": "1" if grey else "0",
        "page_bg": PAGE_GREY_HEX if grey else "FFFFFF",
        "html_bg": "#e2e8f0" if grey else "#ffffff",
        "card_bg": "FFFFFF" if grey else CARD_GREY_HEX,
        "html_card_bg": "#ffffff" if grey else "#f8fafc",
        "obj_bg": "FFFFFF" if grey else TIP_BG_HEX,
        "html_obj_bg": "#ffffff" if grey else "#e0e7ff",
        "card_border": "94A3B8" if grey else "CBD5E1",
        "html_border": "#94a3b8" if grey else "#cbd5e1",
        "nav_pill_bg": "F1F5F9" if grey else "E2E8F0",
    }


def _safe_filename(name: str, fallback: str = "Untitled_Guide") -> str:
    cleaned = "".join(c if c.isalnum() or c in " -_" else "_" for c in (name or "").strip()).strip()
    return cleaned or fallback


def _extract_meta(meta: dict, step_count: int) -> dict:
    """Normalize project metadata with clean neutral defaults and no empty-field artifacts."""
    title = (meta.get("title") or "").strip() or DEFAULT_GUIDE_TITLE
    subtitle = (meta.get("subtitle") or "").strip()
    objective = (meta.get("objective") or "").strip()
    author = (meta.get("author") or "").strip()
    organization = (meta.get("organization") or "").strip()
    date_str = (meta.get("date") or "").strip() or datetime.now().strftime("%Y-%m-%d")
    theme = (meta.get("theme") or "grey").strip().lower() or "grey"

    meta_parts: list[str] = []
    if author:
        meta_parts.append(f"Author: {author}")
    if organization:
        meta_parts.append(organization)
    meta_parts.append(f"Date: {date_str}")
    meta_parts.append(f"Total Steps: {step_count}")

    return {
        "title": title,
        "subtitle": subtitle,
        "objective": objective,
        "author": author,
        "organization": organization,
        "date": date_str,
        "theme": theme,
        "meta_parts": meta_parts,
    }


def _save_framed_png(
    img: Image.Image,
    dest_path: str,
    border_px: int = 2,
    border_color: str = "#64748B",
) -> tuple[int, int]:
    """Add a crisp slate border around a screenshot and save as PNG."""
    out = ImageOps.expand(img, border=border_px, fill=border_color) if border_px > 0 else img
    out.save(dest_path, format="PNG")
    return out.size


# ---------------------------------------------------------------------------
# Cross-Platform Font Discovery (for Pure-Python PDF fallback)
# ---------------------------------------------------------------------------

def _latin1_safe(text: str) -> str:
    """Transliterate common Unicode punctuation when falling back to core PDF fonts."""
    replacements = {
        "\u2192": "->",
        "\u2190": "<-",
        "\u21d2": "=>",
        "\u2014": "--",
        "\u2013": "-",
        "\u2022": "*",
        "\u2026": "...",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u00a0": " ",
    }
    for src, dst in replacements.items():
        text = text.replace(src, dst)
    return text.encode("latin-1", errors="replace").decode("latin-1")


@lru_cache(maxsize=1)
def _discover_pdf_fonts() -> tuple[dict[str, str], dict[str, str]]:
    """Locate cross-platform TrueType fonts (DejaVu Sans / Segoe UI / Arial / Liberation / Noto)."""
    search_roots: list[str] = []
    if sys.platform == "win32":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        local_app = os.environ.get("LOCALAPPDATA", "")
        search_roots.extend([
            os.path.join(windir, "Fonts"),
            os.path.join(local_app, "Microsoft", "Windows", "Fonts") if local_app else "",
        ])
    elif sys.platform == "darwin":
        search_roots.extend([
            "/System/Library/Fonts/Supplemental",
            "/System/Library/Fonts",
            "/Library/Fonts",
            os.path.expanduser("~/Library/Fonts"),
        ])
    else:
        search_roots.extend([
            "/usr/share/fonts",
            "/usr/local/share/fonts",
            os.path.expanduser("~/.local/share/fonts"),
            os.path.expanduser("~/.fonts"),
        ])

    file_index: dict[str, str] = {}
    for root in search_roots:
        if not root or not os.path.isdir(root):
            continue
        for dirpath, _, filenames in os.walk(root):
            for fname in filenames:
                if fname.lower().endswith(".ttf"):
                    file_index.setdefault(fname.lower(), os.path.join(dirpath, fname))

    sans_families = [
        ("dejavusans.ttf", "dejavusans-bold.ttf", "dejavusans-oblique.ttf", "dejavusans-boldoblique.ttf"),
        ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"),
        ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
        ("arial.ttf", "arial bold.ttf", "arial italic.ttf", "arial bold italic.ttf"),
        ("liberationsans-regular.ttf", "liberationsans-bold.ttf", "liberationsans-italic.ttf", "liberationsans-bolditalic.ttf"),
        ("notosans-regular.ttf", "notosans-bold.ttf", "notosans-italic.ttf", "notosans-bolditalic.ttf"),
    ]
    sans_paths: dict[str, str] = {}
    for reg, bold, ital, bital in sans_families:
        if reg in file_index:
            sans_paths = {
                "": file_index[reg],
                "B": file_index.get(bold, file_index[reg]),
                "I": file_index.get(ital, file_index[reg]),
                "BI": file_index.get(bital, file_index.get(bold, file_index[reg])),
            }
            break

    mono_families = [
        ("dejavusansmono.ttf", "dejavusansmono-bold.ttf"),
        ("consola.ttf", "consolab.ttf"),
        ("liberationmono-regular.ttf", "liberationmono-bold.ttf"),
        ("cour.ttf", "courbd.ttf"),
        ("courier new.ttf", "courier new bold.ttf"),
    ]
    mono_paths: dict[str, str] = {}
    for reg, bold in mono_families:
        if reg in file_index:
            mono_paths = {
                "": file_index[reg],
                "B": file_index.get(bold, file_index[reg]),
            }
            break

    return sans_paths, mono_paths


# ---------------------------------------------------------------------------
# LibreOffice Detection & DOCX Helpers
# ---------------------------------------------------------------------------

def find_libreoffice_binary() -> Optional[str]:
    """Find a LibreOffice executable across Linux, macOS, and Windows."""
    for cmd in ("soffice", "libreoffice"):
        found = shutil.which(cmd)
        if found:
            return found

    candidates: list[str] = []
    if sys.platform == "darwin":
        candidates.extend([
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            os.path.expanduser("~/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        ])
    elif sys.platform == "win32":
        for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)"):
            base = os.environ.get(env_var, "")
            if base:
                candidates.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
        local_app = os.environ.get("LOCALAPPDATA", "")
        if local_app:
            candidates.append(os.path.join(local_app, "Programs", "LibreOffice", "program", "soffice.exe"))

    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=110, bottom=110, left=160, right=160) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color_hex: str = BORDER_HEX, sz: str = "8") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_page_background(doc: Document, fill_hex: str) -> None:
    """Apply a page background color to the DOCX (renders in Word & LibreOffice)."""
    bg = parse_xml(f'<w:background {nsdecls("w")} w:color="{fill_hex}"/>')
    doc.element.insert(0, bg)
    settings = doc.settings.element
    if settings.find(qn("w:displayBackgroundShape")) is None:
        settings.append(parse_xml(f'<w:displayBackgroundShape {nsdecls("w")}/>'))


def _apply_docx_style_font(style, font_name: str) -> None:
    """Set cross-platform rFonts attributes on a python-docx style."""
    style.font.name = font_name
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)


def _add_page_number_footer(section, font_name: str) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run_lbl = p.add_run("Page ")
    run_lbl.font.name = font_name
    run_lbl.font.size = Pt(9)
    run_lbl.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
    fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
    p._p.append(fld)


# ---------------------------------------------------------------------------
# Individual Step Image & Bundle Helpers
# ---------------------------------------------------------------------------

def export_step_image(
    step: dict,
    out_image_path: str,
    framed: bool = True,
    border_px: int = 2,
    border_color: str = "#64748B",
) -> str:
    """Render and export a single step's annotated screenshot to PNG/JPEG/WEBP/BMP."""
    raw_path = step.get("raw_path", "")
    if not raw_path or not os.path.exists(raw_path):
        raise FileNotFoundError(f"Step screenshot not found: {raw_path!r}")

    rendered = render_annotated_image(
        raw_path,
        step.get("annotations", []),
        crop=step.get("crop"),
    )
    if framed and border_px > 0:
        rendered = ImageOps.expand(rendered, border=border_px, fill=border_color)

    out_abs = os.path.abspath(out_image_path)
    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    ext = os.path.splitext(out_abs)[1].lower()
    if ext in (".jpg", ".jpeg"):
        rendered.convert("RGB").save(out_abs, format="JPEG", quality=95)
    elif ext == ".webp":
        rendered.save(out_abs, format="WEBP", quality=95)
    elif ext == ".bmp":
        rendered.convert("RGB").save(out_abs, format="BMP")
    else:
        rendered.save(out_abs, format="PNG")
    return out_image_path


def export_step_images(
    project: dict,
    out_dir: str,
    prefix: str = "step",
    ext: str = "png",
    framed: bool = True,
) -> list[str]:
    """Export rendered annotated images for all steps in a project into out_dir."""
    os.makedirs(out_dir, exist_ok=True)
    ext_clean = ext.lstrip(".").lower() or "png"
    exported: list[str] = []
    for idx, step in enumerate(project.get("steps", []), start=1):
        raw_path = step.get("raw_path", "")
        if not raw_path or not os.path.exists(raw_path):
            continue
        out_path = os.path.join(out_dir, f"{prefix}_{idx:02d}.{ext_clean}")
        export_step_image(step, out_path, framed=framed)
        exported.append(out_path)
    return exported


def export_bundle(
    project: dict,
    out_dir: str,
    base_name: Optional[str] = None,
    formats: Optional[list[str]] = None,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> dict[str, str]:
    """Export a full multi-format guide bundle (DOCX, PDF, PPTX, MD, HTML) into out_dir."""
    os.makedirs(out_dir, exist_ok=True)
    meta = project.get("meta", {})
    stem = _safe_filename(base_name or meta.get("title") or DEFAULT_GUIDE_TITLE)
    req_formats = [f.lower().lstrip(".") for f in (formats or ["docx", "pdf", "pptx", "md", "html"])]

    results: dict[str, str] = {}
    docx_path: Optional[str] = None

    if "docx" in req_formats:
        docx_path = os.path.join(out_dir, f"{stem}.docx")
        results["docx"] = export_docx(project, docx_path, progress_cb=progress_cb)

    if "pdf" in req_formats:
        pdf_path = os.path.join(out_dir, f"{stem}.pdf")
        results["pdf"] = export_pdf(project, pdf_path, docx_path=docx_path, progress_cb=progress_cb)

    if "pptx" in req_formats:
        results["pptx"] = export_pptx(project, os.path.join(out_dir, f"{stem}.pptx"))

    if "md" in req_formats or "markdown" in req_formats:
        results["md"] = export_markdown(project, os.path.join(out_dir, f"{stem}.md"))

    if "html" in req_formats:
        results["html"] = export_html(project, os.path.join(out_dir, f"{stem}.html"))

    return results


# ---------------------------------------------------------------------------
# DOCX Export
# ---------------------------------------------------------------------------

def export_docx(
    project: dict,
    out_docx_path: str,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> str:
    """Build a polished DOCX guide with grey or white theme, red accents, and annotated screenshots."""
    raw_meta = project.get("meta", {})
    steps = project.get("steps", [])
    meta = _extract_meta(raw_meta, len(steps))
    palette = _theme_palette(meta["theme"])
    grey_theme = palette["is_grey"] == "1"
    font_name = _office_font_name()

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)
    _add_page_number_footer(section, font_name)

    if grey_theme:
        _set_page_background(doc, palette["page_bg"])

    normal_style = doc.styles["Normal"]
    _apply_docx_style_font(normal_style, font_name)
    normal_style.font.size = Pt(10.5)
    normal_style.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    # Cover / Header Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.autofit = False
    banner_tbl.columns[0].width = Inches(7.2)
    bcell = banner_tbl.cell(0, 0)
    bcell.width = Inches(7.2)
    _set_cell_shading(bcell, NAVY_HEX)
    _set_cell_margins(bcell, top=180, bottom=180, left=220, right=220)

    tp = bcell.paragraphs[0]
    tp.paragraph_format.space_before = Pt(0)
    tp.paragraph_format.space_after = Pt(4)
    trun = tp.add_run(meta["title"])
    trun.bold = True
    trun.font.name = font_name
    trun.font.size = Pt(18)
    trun.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    if meta["subtitle"]:
        sp = bcell.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(2)
        srun = sp.add_run(meta["subtitle"])
        srun.font.name = font_name
        srun.font.size = Pt(10.5)
        srun.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    mp = doc.add_paragraph()
    mp.paragraph_format.space_before = Pt(6)
    mp.paragraph_format.space_after = Pt(8)
    mrun = mp.add_run("   |   ".join(meta["meta_parts"]))
    mrun.bold = True
    mrun.font.name = font_name
    mrun.font.size = Pt(9.5)
    mrun.font.color.rgb = RGBColor(0x33, 0x41, 0x55)

    if meta["objective"]:
        obj_tbl = doc.add_table(rows=1, cols=1)
        obj_tbl.autofit = False
        obj_tbl.columns[0].width = Inches(7.2)
        ocell = obj_tbl.cell(0, 0)
        ocell.width = Inches(7.2)
        _set_cell_shading(ocell, palette["obj_bg"])
        _set_cell_margins(ocell, top=110, bottom=110, left=160, right=160)
        _set_table_borders(obj_tbl, color_hex=palette["card_border"], sz="8")
        op = ocell.paragraphs[0]
        op.paragraph_format.space_after = Pt(0)
        olbl = op.add_run("Objective: ")
        olbl.bold = True
        olbl.font.name = font_name
        olbl.font.color.rgb = RGBColor(0xDC, 0x26, 0x26)
        oval = op.add_run(meta["objective"])
        oval.font.name = font_name

        spacer = doc.add_paragraph()
        spacer.paragraph_format.space_before = Pt(2)
        spacer.paragraph_format.space_after = Pt(4)

    max_img_width_in = 6.7
    max_img_height_in = 4.4

    with tempfile.TemporaryDirectory() as tmpdir:
        for idx, step in enumerate(steps, start=1):
            if progress_cb:
                progress_cb(f"Rendering step {idx}/{len(steps)}...")

            card_tbl = doc.add_table(rows=1, cols=1)
            card_tbl.autofit = False
            card_tbl.columns[0].width = Inches(7.2)
            row_trPr = card_tbl.rows[0]._tr.get_or_add_trPr()
            row_trPr.append(OxmlElement("w:cantSplit"))

            cell = card_tbl.cell(0, 0)
            cell.width = Inches(7.2)
            _set_cell_shading(cell, palette["card_bg"])
            _set_cell_margins(cell, top=130, bottom=130, left=160, right=160)
            _set_table_borders(card_tbl, color_hex=palette["card_border"], sz="8")

            hp = cell.paragraphs[0]
            hp.paragraph_format.space_before = Pt(0)
            hp.paragraph_format.space_after = Pt(4)

            badge_run = hp.add_run(f"[ STEP {idx} ] ")
            badge_run.bold = True
            badge_run.font.name = font_name
            badge_run.font.size = Pt(11.5)
            badge_run.font.color.rgb = RGBColor(0xDC, 0x26, 0x26)

            title_text = (step.get("title") or "").strip() or f"Step {idx}"
            title_run = hp.add_run(title_text)
            title_run.bold = True
            title_run.font.name = font_name
            title_run.font.size = Pt(12.5)
            title_run.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

            menu_path = (step.get("menu_path") or "").strip()
            if menu_path:
                pp = cell.add_paragraph()
                pp.paragraph_format.space_before = Pt(0)
                pp.paragraph_format.space_after = Pt(4)
                plbl = pp.add_run("Navigation: ")
                plbl.bold = True
                plbl.font.name = font_name
                plbl.font.size = Pt(9.5)
                plbl.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                pval = pp.add_run(menu_path)
                pval.bold = True
                pval.font.name = font_name
                pval.font.size = Pt(9.5)
                pval.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)

            desc = (step.get("description") or "").strip()
            if desc:
                dp = cell.add_paragraph()
                dp.paragraph_format.space_before = Pt(0)
                dp.paragraph_format.space_after = Pt(6)
                drun = dp.add_run(desc)
                drun.font.name = font_name

            note = (step.get("note") or "").strip()
            if note:
                np = cell.add_paragraph()
                np.paragraph_format.space_before = Pt(0)
                np.paragraph_format.space_after = Pt(6)
                nlbl = np.add_run("Note: ")
                nlbl.bold = True
                nlbl.font.name = font_name
                nlbl.font.size = Pt(9.5)
                nlbl.font.color.rgb = RGBColor(0xB9, 0x1C, 0x1C)
                nval = np.add_run(note)
                nval.font.name = font_name
                nval.font.size = Pt(9.5)
                nval.font.color.rgb = RGBColor(0x33, 0x41, 0x55)

            raw_path = step.get("raw_path", "")
            if raw_path and os.path.exists(raw_path):
                rendered = render_annotated_image(
                    raw_path,
                    step.get("annotations", []),
                    crop=step.get("crop"),
                )
                png_path = os.path.join(tmpdir, f"step_{idx}.png")
                w_px, h_px = _save_framed_png(rendered, png_path)

                aspect = h_px / max(1, w_px)
                target_w = max_img_width_in
                target_h = target_w * aspect
                if target_h > max_img_height_in:
                    target_h = max_img_height_in
                    target_w = target_h / aspect

                ip = cell.add_paragraph()
                ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                ip.paragraph_format.space_before = Pt(4)
                ip.paragraph_format.space_after = Pt(2)
                ip.add_run().add_picture(png_path, width=Inches(target_w))

                cp = cell.add_paragraph()
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cp.paragraph_format.space_before = Pt(0)
                cp.paragraph_format.space_after = Pt(2)
                crun = cp.add_run(f"Figure {idx}: {title_text}")
                crun.italic = True
                crun.font.name = font_name
                crun.font.size = Pt(9)
                crun.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

            gap = doc.add_paragraph()
            gap.paragraph_format.space_before = Pt(0)
            gap.paragraph_format.space_after = Pt(6)

    os.makedirs(os.path.dirname(os.path.abspath(out_docx_path)), exist_ok=True)
    doc.save(out_docx_path)
    return out_docx_path


# ---------------------------------------------------------------------------
# PDF Export (LibreOffice + Cross-Platform Pure-Python fpdf2 Fallback)
# ---------------------------------------------------------------------------

def convert_docx_to_pdf(docx_path: str, out_pdf_path: str) -> str:
    """Convert DOCX to PDF using LibreOffice headless if installed."""
    lo_bin = find_libreoffice_binary()
    if not lo_bin:
        raise FileNotFoundError("LibreOffice (soffice/libreoffice) is not installed.")

    out_abs = os.path.abspath(out_pdf_path)
    out_dir = os.path.dirname(out_abs)
    os.makedirs(out_dir, exist_ok=True)

    popen_kwargs: dict = {}
    if sys.platform == "win32" and hasattr(subprocess, "CREATE_NO_WINDOW"):
        popen_kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW

    with tempfile.TemporaryDirectory() as lo_profile_dir:
        profile_uri = Path(lo_profile_dir).resolve().as_uri()
        subprocess.run(
            [
                lo_bin,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--norestore",
                "--convert-to",
                "pdf",
                "--outdir",
                out_dir,
                os.path.abspath(docx_path),
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
            timeout=120,
            **popen_kwargs,
        )

    generated_pdf = os.path.join(
        out_dir,
        os.path.splitext(os.path.basename(docx_path))[0] + ".pdf",
    )
    if not os.path.exists(generated_pdf):
        raise RuntimeError(f"LibreOffice did not produce expected PDF at {generated_pdf}")
    if os.path.abspath(generated_pdf) != out_abs:
        os.replace(generated_pdf, out_abs)
    return out_pdf_path


class _StepGuideFPDF(FPDF):
    """Custom FPDF subclass with persistent page background and footer numbering."""

    def __init__(self, page_bg_rgb: tuple[int, int, int], sans_family: str, encode_fn: Callable[[str], str]):
        super().__init__(orientation="P", unit="mm", format="Letter")
        self._page_bg_rgb = page_bg_rgb
        self._sans_family = sans_family
        self._encode = encode_fn
        self.set_page_background(page_bg_rgb)
        self.alias_nb_pages()

    def footer(self) -> None:
        self.set_y(-11.5)
        self.set_font(self._sans_family, "", 9)
        self.set_text_color(0x47, 0x55, 0x69)
        self.cell(0, 6, self._encode(f"Page {self.page_no()} / {{nb}}"), align="R")


def _measure_lines(pdf: FPDF, width: float, line_h: float, text: str) -> list[str]:
    if not text:
        return []
    return list(pdf.multi_cell(width, line_h, text, dry_run=True, output=MethodReturnValue.LINES))


def export_pdf_pure_python(
    project: dict,
    out_pdf_path: str,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> str:
    """Pure-Python cross-platform PDF generator (works without LibreOffice on Windows/macOS/Linux)."""
    raw_meta = project.get("meta", {})
    steps = project.get("steps", [])
    meta = _extract_meta(raw_meta, len(steps))
    palette = _theme_palette(meta["theme"])
    grey_theme = palette["is_grey"] == "1"

    sans_paths, mono_paths = _discover_pdf_fonts()
    page_bg_rgb = _hex_to_rgb(palette["page_bg"])
    card_bg_rgb = _hex_to_rgb(palette["card_bg"])
    obj_bg_rgb = _hex_to_rgb(palette["obj_bg"])
    border_rgb = _hex_to_rgb(palette["card_border"])
    nav_bg_rgb = _hex_to_rgb(palette["nav_pill_bg"])
    navy_rgb = _hex_to_rgb(NAVY_HEX)
    red_rgb = _hex_to_rgb(RED_HEX)
    amber_bg_rgb = _hex_to_rgb(LIGHT_AMBER_HEX)

    has_unicode_sans = bool(sans_paths)
    sans_family = "AppSans" if has_unicode_sans else "Helvetica"
    mono_family = "AppMono" if mono_paths else ("AppSans" if has_unicode_sans else "Courier")
    encode_sans = (lambda s: s) if has_unicode_sans else _latin1_safe
    encode_mono = (lambda s: s) if mono_paths or has_unicode_sans else _latin1_safe

    pdf = _StepGuideFPDF(page_bg_rgb=page_bg_rgb, sans_family=sans_family, encode_fn=encode_sans)
    if sans_paths:
        for style_key, fpath in sans_paths.items():
            pdf.add_font("AppSans", style_key, fpath)
    if mono_paths:
        for style_key, fpath in mono_paths.items():
            pdf.add_font("AppMono", style_key, fpath)

    margin_x = 16.0
    margin_top = 14.0
    page_bottom = 264.0  # Leaves space for footer on Letter (279.4 mm tall)
    pdf.set_margins(margin_x, margin_top, margin_x)
    pdf.set_auto_page_break(auto=False)
    pdf.add_page()

    content_w = pdf.w - 2 * margin_x
    pad_x = 5.0
    pad_y = 4.5
    inner_w = content_w - 2 * pad_x

    # --- Header Banner ---
    title_str = encode_sans(meta["title"])
    subtitle_str = encode_sans(meta["subtitle"])

    pdf.set_font(sans_family, "B", 17.5)
    title_lines = _measure_lines(pdf, inner_w, 7.2, title_str)
    sub_lines: list[str] = []
    if subtitle_str:
        pdf.set_font(sans_family, "", 10.5)
        sub_lines = _measure_lines(pdf, inner_w, 5.0, subtitle_str)

    banner_h = 5.5 + len(title_lines) * 7.2 + (2.0 + len(sub_lines) * 5.0 if sub_lines else 0.0) + 5.5
    y = margin_top
    pdf.set_fill_color(*navy_rgb)
    pdf.rect(margin_x, y, content_w, banner_h, style="F", round_corners=True, corner_radius=2.5)

    pdf.set_xy(margin_x + pad_x, y + 5.5)
    pdf.set_font(sans_family, "B", 17.5)
    pdf.set_text_color(255, 255, 255)
    pdf.multi_cell(inner_w, 7.2, title_str)
    if sub_lines:
        pdf.set_xy(margin_x + pad_x, pdf.get_y() + 1.5)
        pdf.set_font(sans_family, "", 10.5)
        pdf.set_text_color(0xCB, 0xD5, 0xE1)
        pdf.multi_cell(inner_w, 5.0, subtitle_str)

    y += banner_h + 3.5

    # --- Metadata Line ---
    meta_line = encode_sans("   |   ".join(meta["meta_parts"]))

    pdf.set_font(sans_family, "B", 9.2)
    meta_lines = _measure_lines(pdf, content_w - 2, 4.6, meta_line)
    pdf.set_xy(margin_x + 1, y)
    pdf.set_text_color(0x33, 0x41, 0x55)
    pdf.multi_cell(content_w - 2, 4.6, meta_line)
    y += len(meta_lines) * 4.6 + 3.0

    # --- Objective Card ---
    objective_raw = meta["objective"]
    if objective_raw:
        obj_text = encode_sans(f"Objective: {objective_raw}")
        pdf.set_font(sans_family, "B", 10.0)
        obj_lines = _measure_lines(pdf, inner_w, 4.8, obj_text)
        obj_h = 3.8 + len(obj_lines) * 4.8 + 3.8

        pdf.set_fill_color(*obj_bg_rgb)
        pdf.set_draw_color(*border_rgb)
        pdf.set_line_width(0.35)
        pdf.rect(margin_x, y, content_w, obj_h, style="DF", round_corners=True, corner_radius=2.0)

        pdf.set_margins(margin_x + pad_x, margin_top, margin_x + pad_x)
        pdf.set_xy(margin_x + pad_x, y + 3.8)
        pdf.set_font(sans_family, "B", 10.0)
        pdf.set_text_color(*red_rgb)
        pdf.write(4.8, encode_sans("Objective: "))
        pdf.set_font(sans_family, "", 10.0)
        pdf.set_text_color(0x1E, 0x29, 0x3B)
        pdf.write(4.8, encode_sans(objective_raw))
        pdf.set_margins(margin_x, margin_top, margin_x)
        y += obj_h + 4.5

    # --- Step Cards ---
    max_img_w_mm = inner_w - 4.0
    default_max_img_h_mm = 112.0
    min_img_h_mm = 52.0
    badge_radius = 3.6
    title_indent = badge_radius * 2 + 3.2

    with tempfile.TemporaryDirectory() as tmpdir:
        for idx, step in enumerate(steps, start=1):
            if progress_cb:
                progress_cb(f"Rendering PDF step {idx}/{len(steps)}...")

            raw_step_title = (step.get("title") or "").strip() or f"Step {idx}"
            title_text = encode_sans(raw_step_title)
            menu_path = encode_mono((step.get("menu_path") or "").strip())
            desc_text = encode_sans((step.get("description") or "").strip())
            note_text = encode_sans((step.get("note") or "").strip())

            # Measure text sections
            pdf.set_font(sans_family, "B", 12.0)
            title_lines = _measure_lines(pdf, inner_w - title_indent, 5.6, title_text)
            header_h = max(badge_radius * 2, len(title_lines) * 5.6)

            nav_lines: list[str] = []
            nav_h = 0.0
            if menu_path:
                pdf.set_font(mono_family, "B", 9.0)
                nav_lines = _measure_lines(pdf, inner_w - 4.0, 4.4, f"Navigation: {menu_path}")
                nav_h = len(nav_lines) * 4.4 + 2.6

            desc_lines: list[str] = []
            desc_h = 0.0
            if desc_text:
                pdf.set_font(sans_family, "", 10.0)
                desc_lines = _measure_lines(pdf, inner_w, 4.8, desc_text)
                desc_h = len(desc_lines) * 4.8

            note_lines: list[str] = []
            note_h = 0.0
            if note_text:
                pdf.set_font(sans_family, "B", 9.3)
                note_lines = _measure_lines(pdf, inner_w - 5.0, 4.5, f"Note: {note_text}")
                note_h = len(note_lines) * 4.5 + 4.4

            # Render annotated image if present
            png_path: Optional[str] = None
            img_w_mm = 0.0
            img_h_mm = 0.0
            cap_h = 0.0
            cap_lines: list[str] = []
            raw_path = step.get("raw_path", "")
            if raw_path and os.path.exists(raw_path):
                rendered = render_annotated_image(
                    raw_path,
                    step.get("annotations", []),
                    crop=step.get("crop"),
                )
                png_path = os.path.join(tmpdir, f"pdf_step_{idx}.png")
                w_px, h_px = _save_framed_png(rendered, png_path)
                aspect = h_px / max(1, w_px)
                img_w_mm = max_img_w_mm
                img_h_mm = img_w_mm * aspect
                if img_h_mm > default_max_img_h_mm:
                    img_h_mm = default_max_img_h_mm
                    img_w_mm = img_h_mm / aspect

                pdf.set_font(sans_family, "I", 8.5)
                cap_text = encode_sans(f"Figure {idx}: {raw_step_title}")
                cap_lines = _measure_lines(pdf, inner_w, 4.0, cap_text)
                cap_h = len(cap_lines) * 4.0 + 1.2

            text_block_h = (
                pad_y * 2
                + header_h
                + (2.2 + nav_h if nav_h else 0.0)
                + (2.4 + desc_h if desc_h else 0.0)
                + (2.4 + note_h if note_h else 0.0)
            )
            img_block_h = (3.0 + img_h_mm + cap_h) if png_path else 0.0
            card_h = text_block_h + img_block_h

            # Check if card fits on current page; if not, start a new page
            if y + card_h > page_bottom and y > margin_top + 2.0:
                pdf.add_page()
                y = margin_top

            # If on a fresh page and card is slightly taller due to tall screenshot, scale screenshot down cleanly
            available_page_h = page_bottom - y
            if png_path and card_h > available_page_h:
                max_fit_img_h = available_page_h - text_block_h - cap_h - 3.0
                if max_fit_img_h >= min_img_h_mm and img_h_mm > 0:
                    scale = max_fit_img_h / img_h_mm
                    img_h_mm *= scale
                    img_w_mm *= scale
                    img_block_h = 3.0 + img_h_mm + cap_h
                    card_h = text_block_h + img_block_h

            # Draw outer card frame
            card_start_page = pdf.page_no()
            draw_card_h = min(card_h, page_bottom - y)
            pdf.set_fill_color(*card_bg_rgb)
            pdf.set_draw_color(*border_rgb)
            pdf.set_line_width(0.35)
            pdf.rect(margin_x, y, content_w, draw_card_h, style="DF", round_corners=True, corner_radius=2.5)

            cur_y = y + pad_y

            # Red circular step badge + number
            cx = margin_x + pad_x + badge_radius
            cy = cur_y + badge_radius
            pdf.set_fill_color(*red_rgb)
            pdf.circle(cx, cy, badge_radius, style="F")
            badge_str = str(idx)
            badge_pt = 9.5 if len(badge_str) <= 2 else 8.0
            pdf.set_font(sans_family, "B", badge_pt)
            pdf.set_text_color(255, 255, 255)
            pdf.set_xy(margin_x + pad_x, cy - 2.3)
            pdf.cell(badge_radius * 2, 4.6, badge_str, align="C")

            # Step Title
            pdf.set_xy(margin_x + pad_x + title_indent, cur_y + 0.8)
            pdf.set_font(sans_family, "B", 12.0)
            pdf.set_text_color(0x0F, 0x17, 0x2A)
            pdf.multi_cell(inner_w - title_indent, 5.6, title_text)
            cur_y += header_h

            # Navigation path pill
            if menu_path:
                cur_y += 2.2
                pdf.set_fill_color(*nav_bg_rgb)
                pdf.rect(margin_x + pad_x, cur_y, inner_w, nav_h, style="F", round_corners=True, corner_radius=1.2)
                pdf.set_margins(margin_x + pad_x + 2.0, margin_top, margin_x + pad_x + 2.0)
                pdf.set_xy(margin_x + pad_x + 2.0, cur_y + 1.3)
                pdf.set_font(sans_family, "B", 9.0)
                pdf.set_text_color(0x47, 0x55, 0x69)
                pdf.write(4.4, encode_sans("Navigation: "))
                pdf.set_font(mono_family, "B", 9.0)
                pdf.set_text_color(0x1D, 0x4E, 0xD8)
                pdf.write(4.4, menu_path)
                pdf.set_margins(margin_x, margin_top, margin_x)
                cur_y += nav_h

            # Description
            if desc_text:
                cur_y += 2.4
                pdf.set_xy(margin_x + pad_x, cur_y)
                pdf.set_font(sans_family, "", 10.0)
                pdf.set_text_color(0x1E, 0x29, 0x3B)
                for line in desc_lines:
                    if cur_y + 4.8 > page_bottom - 3.0:
                        pdf.add_page()
                        cur_y = margin_top + pad_y
                    pdf.set_xy(margin_x + pad_x, cur_y)
                    pdf.cell(inner_w, 4.8, line)
                    cur_y += 4.8

            # Note box
            if note_text:
                cur_y += 2.4
                if cur_y + note_h > page_bottom - 3.0:
                    pdf.add_page()
                    cur_y = margin_top + pad_y
                pdf.set_fill_color(*amber_bg_rgb)
                pdf.set_draw_color(0xFD, 0xBA, 0x74)
                pdf.set_line_width(0.3)
                pdf.rect(margin_x + pad_x, cur_y, inner_w, note_h, style="DF", round_corners=True, corner_radius=1.5)
                pdf.set_margins(margin_x + pad_x + 2.5, margin_top, margin_x + pad_x + 2.5)
                pdf.set_xy(margin_x + pad_x + 2.5, cur_y + 2.2)
                pdf.set_font(sans_family, "B", 9.3)
                pdf.set_text_color(0xB9, 0x1C, 0x1C)
                pdf.write(4.5, encode_sans("Note: "))
                pdf.set_font(sans_family, "", 9.3)
                pdf.set_text_color(0x7C, 0x2D, 0x12)
                pdf.write(4.5, note_text)
                pdf.set_margins(margin_x, margin_top, margin_x)
                cur_y += note_h

            # Framed annotated screenshot + caption
            if png_path:
                cur_y += 3.0
                if cur_y + img_h_mm + cap_h > page_bottom - 2.0:
                    pdf.add_page()
                    cur_y = margin_top + pad_y
                img_x = margin_x + (content_w - img_w_mm) / 2.0
                pdf.image(png_path, x=img_x, y=cur_y, w=img_w_mm, h=img_h_mm)
                cur_y += img_h_mm + 1.2
                pdf.set_xy(margin_x + pad_x, cur_y)
                pdf.set_font(sans_family, "I", 8.5)
                pdf.set_text_color(0x47, 0x55, 0x69)
                pdf.multi_cell(inner_w, 4.0, encode_sans(f"Figure {idx}: {raw_step_title}"), align="C")
                cur_y += cap_h

            if pdf.page_no() == card_start_page:
                y = max(y + draw_card_h, cur_y + pad_y) + 4.5
            else:
                y = cur_y + pad_y + 4.5

    out_abs = os.path.abspath(out_pdf_path)
    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    pdf.output(out_abs)
    return out_pdf_path


def export_pdf(
    project: dict,
    out_pdf_path: str,
    docx_path: Optional[str] = None,
    progress_cb: Optional[Callable[[str], None]] = None,
    prefer_libreoffice: bool = True,
) -> str:
    """Export project to PDF: uses LibreOffice on DOCX when available, otherwise pure-Python fpdf2 fallback."""
    if prefer_libreoffice and find_libreoffice_binary():
        try:
            if docx_path and os.path.exists(docx_path):
                if progress_cb:
                    progress_cb("Converting DOCX to PDF with LibreOffice...")
                return convert_docx_to_pdf(docx_path, out_pdf_path)
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_docx = os.path.join(tmpdir, "guide.docx")
                export_docx(project, tmp_docx, progress_cb=progress_cb)
                if progress_cb:
                    progress_cb("Converting DOCX to PDF with LibreOffice...")
                return convert_docx_to_pdf(tmp_docx, out_pdf_path)
        except Exception:
            # Seamlessly fall back to pure-Python PDF generation if LibreOffice fails
            pass

    if progress_cb:
        progress_cb("Generating PDF (pure-Python engine)...")
    return export_pdf_pure_python(project, out_pdf_path, progress_cb=progress_cb)


# ---------------------------------------------------------------------------
# HTML Export
# ---------------------------------------------------------------------------

def export_html(project: dict, out_html_path: str) -> str:
    """Export a self-contained themed HTML guide with embedded annotated screenshots."""
    raw_meta = project.get("meta", {})
    steps = project.get("steps", [])
    meta = _extract_meta(raw_meta, len(steps))
    palette = _theme_palette(meta["theme"])

    cards_html = []
    for idx, step in enumerate(steps, start=1):
        title = html.escape((step.get("title") or "").strip() or f"Step {idx}")
        menu_path = html.escape((step.get("menu_path") or "").strip())
        desc = html.escape((step.get("description") or "").strip()).replace("\n", "<br>")
        note = html.escape((step.get("note") or "").strip()).replace("\n", "<br>")

        img_tag = ""
        raw_path = step.get("raw_path", "")
        if raw_path and os.path.exists(raw_path):
            rendered = render_annotated_image(raw_path, step.get("annotations", []), crop=step.get("crop"))
            buf = io.BytesIO()
            rendered.save(buf, format="PNG")
            b64 = base64.b64encode(buf.getvalue()).decode("ascii")
            img_tag = (
                f'<div class="shot"><img src="data:image/png;base64,{b64}" alt="Figure {idx}"/>'
                f'<div class="caption">Figure {idx}: {title}</div></div>'
            )

        nav_html = f'<div class="nav-path"><strong>Navigation:</strong> <code>{menu_path}</code></div>' if menu_path else ""
        desc_html = f'<p class="desc">{desc}</p>' if desc else ""
        note_html = f'<div class="note"><strong>Note:</strong> {note}</div>' if note else ""

        cards_html.append(
            f"""
            <section class="step-card" id="step-{idx}" data-step="{idx}" style="--step-delay: {min(idx - 1, 10) * 45}ms;">
              <div class="step-header">
                <span class="step-badge">{idx}</span>
                <h2>{title}</h2>
                <span class="step-chip">Step {idx}</span>
              </div>
              {nav_html}
              {desc_html}
              {note_html}
              {img_tag}
            </section>
            """
        )

    doc_title = html.escape(meta["title"])
    subtitle = html.escape(meta["subtitle"])
    objective = html.escape(meta["objective"])
    meta_items = [html.escape(item) for item in meta["meta_parts"]]
    obj_block = f'\n    <div class="objective"><strong>Objective:</strong> {objective}</div>' if objective else ""
    sub_block = f'\n      <p class="subtitle">{subtitle}</p>' if subtitle else ""

    speed_buttons = "".join(
        f'<button type="button" class="speed-btn{" active" if spd == "1" else ""}" data-speed="{spd}">{spd}x</button>'
        for spd in ("0.5", "1", "1.5", "2", "2.5", "3", "3.5")
    )
    step_blocks = "".join(
        f'<button type="button" class="prog-block" data-jump="{i}" title="Jump to Step {i}">{i}</button>'
        for i in range(1, len(steps) + 1)
    )
    walkthrough_bar = (
        f"""
    <div class="walkthrough-bar" id="walkthroughBar" role="region" aria-label="Interactive Walkthrough Controls">
      <div class="wt-row">
        <div class="wt-controls">
          <button type="button" class="wt-btn wt-play" id="wtPlayBtn">&#9654; Play Walkthrough</button>
          <button type="button" class="wt-btn" id="wtPrevBtn" title="Previous Step">&larr; Prev</button>
          <button type="button" class="wt-btn" id="wtNextBtn" title="Next Step">Next &rarr;</button>
          <button type="button" class="wt-btn" id="wtResetBtn" title="Reset">&#8634;</button>
        </div>
        <div class="wt-speed" aria-label="Playback Speed">
          <span class="wt-label">Speed:</span>
          {speed_buttons}
        </div>
        <div class="wt-status" id="wtStatus">Ready &middot; {len(steps)} steps</div>
      </div>
      <div class="wt-blocks" id="wtBlocks">{step_blocks}</div>
    </div>"""
        if steps
        else ""
    )

    page = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>{doc_title}</title>
<style>
  :root {{
    --bg-page: {palette["html_bg"]};
    --bg-card: {palette["html_card_bg"]};
    --bg-obj: {palette["html_obj_bg"]};
    --border-card: {palette["html_border"]};
    --navy: #1e293b;
    --red: #dc2626;
    --blue: #2563eb;
  }}
  * {{ box-sizing: border-box; }}
  body {{ font-family: 'Segoe UI', 'DejaVu Sans', Arial, system-ui, -apple-system, sans-serif; background: var(--bg-page); color: #1e293b; margin: 0; padding: 28px 16px 48px; }}
  .container {{ max-width: 940px; margin: 0 auto; }}
  .hero {{ background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%); color: #fff; padding: 24px 28px; border-radius: 14px; margin-bottom: 16px; position: relative; overflow: hidden; box-shadow: 0 8px 24px rgba(15,23,42,0.14); }}
  .hero-top {{ display: flex; align-items: center; justify-content: space-between; gap: 16px; flex-wrap: wrap; margin-bottom: 10px; }}
  .pulse-blocks {{ display: inline-flex; align-items: center; gap: 6px; padding: 6px 10px; background: rgba(15,23,42,0.55); border: 1px solid rgba(148,163,184,0.28); border-radius: 8px; }}
  .pulse-block {{ width: 11px; height: 11px; border-radius: 3px; background: #60a5fa; animation: blockWave 1.4s ease-in-out infinite; }}
  .pulse-block:nth-child(2) {{ animation-delay: 0.14s; background: #93c5fd; }}
  .pulse-block:nth-child(3) {{ animation-delay: 0.28s; background: #f87171; }}
  .pulse-block:nth-child(4) {{ animation-delay: 0.42s; background: #93c5fd; }}
  .pulse-block:nth-child(5) {{ animation-delay: 0.56s; background: #60a5fa; }}
  .pulse-text {{ font-size: 11px; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase; color: #cbd5e1; margin-left: 6px; }}
  body.is-playing .pulse-block {{ background: #ef4444; animation-duration: 0.75s; }}
  .hero-shimmer {{ position: absolute; left: 0; right: 0; bottom: 0; height: 3px; background: linear-gradient(90deg, rgba(96,165,250,0.15) 0%, #ef4444 45%, #60a5fa 70%, rgba(96,165,250,0.15) 100%); background-size: 220% 100%; animation: blockShimmer 2.4s linear infinite; }}
  .hero h1 {{ margin: 0 0 6px; font-size: 26px; line-height: 1.25; }}
  .subtitle {{ margin: 0; color: #cbd5e1; font-size: 14px; }}
  .meta {{ font-size: 13px; color: #334155; font-weight: 600; margin: 0 0 16px 4px; }}
  .objective {{ background: var(--bg-obj); border: 1px solid var(--border-card); border-radius: 10px; padding: 14px 18px; margin-bottom: 18px; }}
  .walkthrough-bar {{ position: sticky; top: 10px; z-index: 20; background: rgba(30,41,59,0.96); backdrop-filter: blur(8px); color: #f8fafc; border: 1px solid #334155; border-radius: 12px; padding: 12px 14px; margin-bottom: 20px; box-shadow: 0 10px 26px rgba(15,23,42,0.18); }}
  .wt-row {{ display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-wrap: wrap; }}
  .wt-controls, .wt-speed {{ display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }}
  .wt-btn {{ background: #334155; color: #f8fafc; border: 1px solid #475569; border-radius: 7px; padding: 6px 11px; font-size: 12.5px; font-weight: 600; cursor: pointer; transition: background 0.15s ease, transform 0.12s ease; }}
  .wt-btn:hover {{ background: #475569; transform: translateY(-1px); }}
  .wt-play {{ background: var(--red); border-color: #ef4444; }}
  .wt-play:hover {{ background: #b91c1c; }}
  .wt-label {{ font-size: 12px; color: #94a3b8; font-weight: 600; margin-right: 2px; }}
  .speed-btn {{ background: #0f172a; color: #cbd5e1; border: 1px solid #334155; border-radius: 6px; padding: 4px 8px; font-size: 12px; font-weight: 700; cursor: pointer; transition: all 0.15s ease; }}
  .speed-btn:hover {{ border-color: #60a5fa; color: #fff; }}
  .speed-btn.active {{ background: var(--blue); border-color: #60a5fa; color: #fff; }}
  .wt-status {{ font-size: 12px; font-weight: 600; color: #cbd5e1; }}
  .wt-blocks {{ display: flex; gap: 5px; flex-wrap: wrap; margin-top: 10px; }}
  .prog-block {{ min-width: 28px; height: 22px; padding: 0 6px; border-radius: 5px; border: 1px solid #475569; background: #0f172a; color: #94a3b8; font-size: 11px; font-weight: 700; cursor: pointer; transition: transform 0.18s ease, background 0.18s ease, color 0.18s ease, border-color 0.18s ease; }}
  .prog-block:hover {{ border-color: #93c5fd; color: #fff; transform: translateY(-1px); }}
  .prog-block.is-done {{ background: #334155; color: #e2e8f0; border-color: #64748b; }}
  .prog-block.is-active {{ background: var(--red); color: #fff; border-color: #fca5a5; transform: scale(1.08); animation: blockPop 0.9s ease-in-out infinite; }}
  .skeleton-bar {{ display: none; height: 10px; border-radius: 6px; margin-bottom: 16px; background: linear-gradient(90deg, #cbd5e1 20%, #f1f5f9 50%, #cbd5e1 80%); background-size: 200% 100%; animation: blockShimmer 1.1s linear infinite; }}
  body.is-loading .skeleton-bar {{ display: block; }}
  .step-card {{ background: var(--bg-card); border: 1.5px solid var(--border-card); border-radius: 12px; padding: 22px 24px; margin-bottom: 20px; box-shadow: 0 2px 6px rgba(15,23,42,0.06); transition: border-color 0.25s ease, box-shadow 0.25s ease, transform 0.25s ease, opacity 0.25s ease; animation: blockReveal 0.42s ease both; animation-delay: var(--step-delay, 0ms); cursor: pointer; }}
  .step-card:hover {{ border-color: #64748b; }}
  body.is-playing .step-card:not(.is-active) {{ opacity: 0.72; }}
  .step-card.is-active {{ border-color: var(--red); box-shadow: 0 0 0 3px rgba(220,38,38,0.18), 0 12px 26px rgba(15,23,42,0.12); transform: translateY(-2px); opacity: 1; }}
  .step-header {{ display: flex; align-items: center; gap: 12px; margin-bottom: 10px; }}
  .step-badge {{ background: var(--red); color: #fff; font-weight: 700; width: 32px; height: 32px; border-radius: 8px; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; transition: transform 0.2s ease; }}
  .step-card.is-active .step-badge {{ transform: scale(1.1); }}
  .step-header h2 {{ margin: 0; font-size: 18px; color: #0f172a; flex: 1; }}
  .step-chip {{ font-size: 11px; font-weight: 700; color: #475569; background: #e2e8f0; border-radius: 6px; padding: 3px 8px; }}
  .step-card.is-active .step-chip {{ background: #fee2e2; color: #b91c1c; }}
  .nav-path {{ font-size: 13px; margin-bottom: 8px; color: #334155; }}
  .nav-path code {{ font-family: 'Cascadia Mono', 'DejaVu Sans Mono', Consolas, Menlo, monospace; background: #f1f5f9; padding: 2px 8px; border-radius: 4px; color: #1d4ed8; font-weight: 600; }}
  .desc {{ margin: 0 0 12px; line-height: 1.55; }}
  .note {{ background: #fff7ed; border: 1px solid #fdba74; border-radius: 6px; padding: 10px 14px; font-size: 13.5px; margin-bottom: 12px; color: #9a3412; }}
  .shot {{ text-align: center; margin-top: 10px; }}
  .shot img {{ max-width: 100%; border: 2px solid #64748b; border-radius: 6px; }}
  .caption {{ font-size: 12.5px; color: #475569; font-style: italic; margin-top: 6px; }}
  @keyframes blockWave {{ 0%, 100% {{ transform: translateY(0) scale(1); opacity: 0.65; }} 50% {{ transform: translateY(-4px) scale(1.18); opacity: 1; }} }}
  @keyframes blockShimmer {{ 0% {{ background-position: 200% 0; }} 100% {{ background-position: -200% 0; }} }}
  @keyframes blockReveal {{ from {{ opacity: 0; transform: translateY(10px); }} to {{ opacity: 1; transform: translateY(0); }} }}
  @keyframes blockPop {{ 0%, 100% {{ box-shadow: 0 0 0 0 rgba(220,38,38,0.45); }} 50% {{ box-shadow: 0 0 0 5px rgba(220,38,38,0); }} }}
  @media print {{
    body {{ background: var(--bg-page); padding: 12px; }}
    .walkthrough-bar, .pulse-blocks, .hero-shimmer, .skeleton-bar, .step-chip {{ display: none !important; }}
    .step-card {{ break-inside: avoid; box-shadow: none; animation: none; opacity: 1 !important; transform: none !important; }}
  }}
</style>
</head>
<body class="is-loading">
  <div class="container">
    <header class="hero">
      <div class="hero-top">
        <div class="pulse-blocks" aria-hidden="true">
          <span class="pulse-block"></span>
          <span class="pulse-block"></span>
          <span class="pulse-block"></span>
          <span class="pulse-block"></span>
          <span class="pulse-block"></span>
          <span class="pulse-text" id="pulseLabel">Interactive Guide</span>
        </div>
      </div>
      <h1>{doc_title}</h1>{sub_block}
      <div class="hero-shimmer" aria-hidden="true"></div>
    </header>
    <div class="meta">{" &nbsp;|&nbsp; ".join(meta_items)}</div>{obj_block}
    <div class="skeleton-bar" aria-hidden="true"></div>{walkthrough_bar}
    <main id="stepsContainer">{"".join(cards_html)}</main>
  </div>
  <script>
  (() => {{
    const cards = Array.from(document.querySelectorAll('.step-card'));
    const blocks = Array.from(document.querySelectorAll('.prog-block'));
    const playBtn = document.getElementById('wtPlayBtn');
    const prevBtn = document.getElementById('wtPrevBtn');
    const nextBtn = document.getElementById('wtNextBtn');
    const resetBtn = document.getElementById('wtResetBtn');
    const statusEl = document.getElementById('wtStatus');
    const pulseLabel = document.getElementById('pulseLabel');
    const speedBtns = Array.from(document.querySelectorAll('.speed-btn'));

    setTimeout(() => document.body.classList.remove('is-loading'), 380);

    if (!cards.length) return;

    let activeIdx = 0;
    let speed = 1;
    let timer = null;
    let playing = false;

    function focusStep(idx, scrollIntoView = true) {{
      activeIdx = Math.max(0, Math.min(cards.length - 1, idx));
      cards.forEach((card, i) => card.classList.toggle('is-active', i === activeIdx));
      blocks.forEach((blk, i) => {{
        blk.classList.toggle('is-active', i === activeIdx);
        blk.classList.toggle('is-done', i < activeIdx);
      }});
      if (statusEl) {{
        statusEl.textContent = `${{playing ? 'Playing' : 'Focused'}} · Step ${{activeIdx + 1}} / ${{cards.length}} (${{speed}}x)`;
      }}
      if (scrollIntoView) {{
        cards[activeIdx].scrollIntoView({{ behavior: 'smooth', block: 'center' }});
      }}
    }}

    function scheduleNext() {{
      if (timer) clearTimeout(timer);
      if (!playing) return;
      const delayMs = Math.round(3200 / speed);
      timer = setTimeout(() => {{
        if (activeIdx + 1 < cards.length) {{
          focusStep(activeIdx + 1, true);
          scheduleNext();
        }} else {{
          stopPlayback();
        }}
      }}, delayMs);
    }}

    function startPlayback() {{
      playing = true;
      document.body.classList.add('is-playing');
      if (playBtn) playBtn.innerHTML = '&#10074;&#10074; Pause';
      if (pulseLabel) pulseLabel.textContent = `Playing ${{speed}}x`;
      if (activeIdx >= cards.length - 1) activeIdx = 0;
      focusStep(activeIdx, true);
      scheduleNext();
    }}

    function stopPlayback() {{
      playing = false;
      if (timer) {{ clearTimeout(timer); timer = null; }}
      document.body.classList.remove('is-playing');
      if (playBtn) playBtn.innerHTML = '&#9654; Play Walkthrough';
      if (pulseLabel) pulseLabel.textContent = 'Interactive Guide';
      if (statusEl) statusEl.textContent = `Step ${{activeIdx + 1}} / ${{cards.length}} (${{speed}}x)`;
    }}

    if (playBtn) playBtn.addEventListener('click', () => (playing ? stopPlayback() : startPlayback()));
    if (prevBtn) prevBtn.addEventListener('click', () => {{ stopPlayback(); focusStep(activeIdx - 1, true); }});
    if (nextBtn) nextBtn.addEventListener('click', () => {{ stopPlayback(); focusStep(activeIdx + 1, true); }});
    if (resetBtn) resetBtn.addEventListener('click', () => {{ stopPlayback(); focusStep(0, true); }});

    speedBtns.forEach((btn) => {{
      btn.addEventListener('click', () => {{
        speed = parseFloat(btn.dataset.speed || '1') || 1;
        speedBtns.forEach((b) => b.classList.toggle('active', b === btn));
        if (pulseLabel && playing) pulseLabel.textContent = `Playing ${{speed}}x`;
        if (statusEl) statusEl.textContent = `${{playing ? 'Playing' : 'Ready'}} · Step ${{activeIdx + 1}} / ${{cards.length}} (${{speed}}x)`;
        if (playing) scheduleNext();
      }});
    }});

    blocks.forEach((blk) => {{
      blk.addEventListener('click', () => {{
        const target = parseInt(blk.dataset.jump || '1', 10) - 1;
        stopPlayback();
        focusStep(target, true);
      }});
    }});

    cards.forEach((card, i) => {{
      card.addEventListener('click', () => {{
        stopPlayback();
        focusStep(i, false);
      }});
    }});

    document.addEventListener('keydown', (e) => {{
      if (e.target && ['INPUT', 'TEXTAREA', 'BUTTON'].includes(e.target.tagName)) return;
      if (e.code === 'Space') {{ e.preventDefault(); playing ? stopPlayback() : startPlayback(); }}
      else if (e.code === 'ArrowRight') {{ stopPlayback(); focusStep(activeIdx + 1, true); }}
      else if (e.code === 'ArrowLeft') {{ stopPlayback(); focusStep(activeIdx - 1, true); }}
    }});

    focusStep(0, false);
  }})();
  </script>
</body>
</html>"""
    os.makedirs(os.path.dirname(os.path.abspath(out_html_path)), exist_ok=True)
    with open(out_html_path, "w", encoding="utf-8") as f:
        f.write(page)
    return out_html_path


# ---------------------------------------------------------------------------
# PPTX Export
# ---------------------------------------------------------------------------

def export_pptx(project: dict, out_pptx_path: str) -> str:
    """Export a 16:9 PowerPoint deck supporting Grey & White themes, red badges, notes, and screenshots."""
    raw_meta = project.get("meta", {})
    steps = project.get("steps", [])
    meta = _extract_meta(raw_meta, len(steps))
    palette = _theme_palette(meta["theme"])
    font_name = _office_font_name()

    prs = Presentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)
    blank_layout = prs.slide_layouts[6]

    def _set_bg(slide, hex_color: str) -> None:
        r, g, b = _hex_to_rgb(hex_color)
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = PptxRGB(r, g, b)

    # Title Slide
    tslide = prs.slides.add_slide(blank_layout)
    _set_bg(tslide, NAVY_HEX)
    tbox = tslide.shapes.add_textbox(PptxInches(1.0), PptxInches(1.7), PptxInches(11.3), PptxInches(4.3))
    tf = tbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = meta["title"]
    p.font.name = font_name
    p.font.size = PptxPt(36)
    p.font.bold = True
    p.font.color.rgb = PptxRGB(0xFF, 0xFF, 0xFF)

    if meta["subtitle"]:
        sp = tf.add_paragraph()
        sp.text = meta["subtitle"]
        sp.space_before = PptxPt(8)
        sp.font.name = font_name
        sp.font.size = PptxPt(20)
        sp.font.color.rgb = PptxRGB(0xCB, 0xD5, 0xE1)

    if meta["objective"]:
        op = tf.add_paragraph()
        op.text = f"Objective: {meta['objective']}"
        op.space_before = PptxPt(14)
        op.font.name = font_name
        op.font.size = PptxPt(15)
        op.font.color.rgb = PptxRGB(0xE2, 0xE8, 0xF0)

    if meta["meta_parts"]:
        ap = tf.add_paragraph()
        ap.text = "  |  ".join(meta["meta_parts"])
        ap.space_before = PptxPt(18)
        ap.font.name = font_name
        ap.font.size = PptxPt(13)
        ap.font.color.rgb = PptxRGB(0x94, 0xA3, 0xB8)

    card_rgb = _hex_to_rgb(palette["card_bg"])
    border_rgb = _hex_to_rgb(palette["card_border"])

    with tempfile.TemporaryDirectory() as tmpdir:
        for idx, step in enumerate(steps, start=1):
            slide = prs.slides.add_slide(blank_layout)
            _set_bg(slide, palette["page_bg"])

            # Card container rectangle
            card = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                PptxInches(0.35),
                PptxInches(0.25),
                PptxInches(12.633),
                PptxInches(7.0),
            )
            card.adjustments[0] = 0.02
            card.fill.solid()
            card.fill.fore_color.rgb = PptxRGB(*card_rgb)
            card.line.color.rgb = PptxRGB(*border_rgb)
            card.line.width = PptxPt(1.0)

            # Header + details
            hbox = slide.shapes.add_textbox(PptxInches(0.6), PptxInches(0.38), PptxInches(12.1), PptxInches(1.35))
            htf = hbox.text_frame
            htf.word_wrap = True
            hp = htf.paragraphs[0]

            r1 = hp.add_run()
            r1.text = f"STEP {idx}: "
            r1.font.name = font_name
            r1.font.size = PptxPt(21)
            r1.font.bold = True
            r1.font.color.rgb = PptxRGB(0xDC, 0x26, 0x26)

            r2 = hp.add_run()
            r2.text = (step.get("title") or "").strip() or f"Step {idx}"
            r2.font.name = font_name
            r2.font.size = PptxPt(21)
            r2.font.bold = True
            r2.font.color.rgb = PptxRGB(0x0F, 0x17, 0x2A)

            sub_lines = []
            menu_path = (step.get("menu_path") or "").strip()
            desc = (step.get("description") or "").strip()
            note = (step.get("note") or "").strip()
            if menu_path:
                sub_lines.append(f"Navigation: {menu_path}")
            if desc:
                sub_lines.append(desc)
            if note:
                sub_lines.append(f"Note: {note}")
            if sub_lines:
                dp = htf.add_paragraph()
                dp.text = "  —  ".join(sub_lines)
                dp.font.name = font_name
                dp.font.size = PptxPt(12.5)
                dp.font.color.rgb = PptxRGB(0x33, 0x41, 0x55)

            raw_path = step.get("raw_path", "")
            if raw_path and os.path.exists(raw_path):
                rendered = render_annotated_image(raw_path, step.get("annotations", []), crop=step.get("crop"))
                png_path = os.path.join(tmpdir, f"slide_{idx}.png")
                w_px, h_px = _save_framed_png(rendered, png_path)

                max_w, max_h = 11.9, 5.25
                aspect = h_px / max(1, w_px)
                w_in = max_w
                h_in = w_in * aspect
                if h_in > max_h:
                    h_in = max_h
                    w_in = h_in / aspect
                left_in = (13.333 - w_in) / 2
                slide.shapes.add_picture(png_path, PptxInches(left_in), PptxInches(1.8), width=PptxInches(w_in))

    os.makedirs(os.path.dirname(os.path.abspath(out_pptx_path)), exist_ok=True)
    prs.save(out_pptx_path)
    return out_pptx_path


# ---------------------------------------------------------------------------
# Markdown Export
# ---------------------------------------------------------------------------

def export_markdown(project: dict, out_md_path: str) -> str:
    """Export a clean Markdown guide with an accompanying _assets image folder."""
    raw_meta = project.get("meta", {})
    steps = project.get("steps", [])
    meta = _extract_meta(raw_meta, len(steps))
    base = os.path.splitext(out_md_path)[0]
    assets_dir = f"{base}_assets"
    assets_rel = os.path.basename(assets_dir)
    os.makedirs(assets_dir, exist_ok=True)

    lines = [
        f"# {meta['title']}",
        "",
    ]
    if meta["subtitle"]:
        lines.append(f"**{meta['subtitle']}**")
        lines.append("")
    if meta["author"]:
        lines.append(f"- **Author:** {meta['author']}")
    if meta["organization"]:
        lines.append(f"- **Organization:** {meta['organization']}")
    lines.append(f"- **Date:** {meta['date']}")
    if meta["objective"]:
        lines.extend(["", f"> **Objective:** {meta['objective']}"])
    lines.append("")

    for idx, step in enumerate(steps, start=1):
        title = (step.get("title") or "").strip() or f"Step {idx}"
        lines.append(f"## Step {idx}: {title}")
        lines.append("")
        menu_path = (step.get("menu_path") or "").strip()
        if menu_path:
            lines.append(f"**Navigation:** `{menu_path}`")
            lines.append("")
        desc = (step.get("description") or "").strip()
        if desc:
            lines.append(desc)
            lines.append("")
        note = (step.get("note") or "").strip()
        if note:
            lines.append(f"> **Note:** {note}")
            lines.append("")
        raw_path = step.get("raw_path", "")
        if raw_path and os.path.exists(raw_path):
            rendered = render_annotated_image(raw_path, step.get("annotations", []), crop=step.get("crop"))
            fname = f"step_{idx}.png"
            _save_framed_png(rendered, os.path.join(assets_dir, fname))
            lines.append(f"![Figure {idx}: {title}](./{assets_rel}/{fname})")
            lines.append("")

    os.makedirs(os.path.dirname(os.path.abspath(out_md_path)), exist_ok=True)
    with open(out_md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return out_md_path
