# StepGuide Studio

**StepGuide Studio** is a cross-platform desktop step-by-step guide recorder and visual tutorial editor for **Windows, macOS, and Linux**. Capture any desktop or browser workflow—recording clicks, navigation paths, and screenshots—annotate every step immediately or in the studio editor, and export polished documentation in **PDF, DOCX, PPTX, HTML, and Markdown**.

---

## Key Features

- **Universal Desktop & Browser Capture**
  - **Record Every Click (Toggleable ON/OFF)**: Automatically captures screenshots, cursor markers, active app names, and window titles on mouse clicks, or toggle click-capture off to capture manually.
  - **Lock to Window / Tab**: Lock recording to a specific application or window so switching tabs or clicking outside your target never records accidental steps.
  - **Annotate Immediately on Capture (QuickAnnotateDialog)**: Optionally open a focused annotation popup right after each captured step to add numbered boxes, arrows, callouts, blurs, crops, titles, and navigation paths—or save that individual step directly as **PDF, Word (`.docx`), PNG, JPEG, or WebP**.
  - **Clean Hotkeys**:
    - `F8` — Clean full-screen snap (no cursor marker, no overlay)
    - `F9` — Snap with cursor marker
    - `F10` — Pause / Resume recording
- **Built-in Visual Annotation Editor**
  - 8 annotation tools: **Numbered Box**, **Box**, **Red Arrow**, **Number Badge**, **Callout Text**, **Blur / Redact**, **Crop**, and **Undo**.
  - Import existing screenshots, capture delayed Clean Snaps (3s), reorder steps, edit titles/navigation paths/descriptions, and save individual annotated steps as **PDF, Word (`.docx`), or image**.
- **One-Click Word / PDF Saving & Multi-Format Exports (Zero External Dependencies Required)**
  - **Direct `Save Word (.docx)` & `Save PDF (.pdf)`**: Save standalone `.docx` or `.pdf` files anywhere with a single click—no extra sidecar files.
  - **`Export All...`**: Generate a complete bundle of **PDF, DOCX, PPTX, HTML, and Markdown** together.
  - **PDF**: Uses LibreOffice when available for maximum fidelity, and includes a built-in **pure-Python PDF engine** (`fpdf2`) so crisp grey-card PDFs with red step badges, navigation paths, notes, and framed screenshots work out of the box on every OS.
  - **DOCX** (`python-docx`): Editable Word documents with styled step cards and embedded screenshots.
  - **PPTX** (`python-pptx`): Presentation slide decks with one step per slide.
  - **HTML**: Self-contained interactive web guide with embedded base64 images.
  - **Markdown**: Portable `.md` guide with organized step image assets.
  - Supports **Grey Background** (default) and **Clean White** visual themes.

---

## Quick Start (From Source)

### 1. Prerequisites

- **Python 3.10+** (with `tkinter` enabled)
  - **Ubuntu / Debian**: `sudo apt-get install python3-tk x11-utils` (and optionally `scrot` / `grim` for Wayland fallback)
  - **macOS**: Grant **Screen Recording** and **Accessibility** permissions to your terminal or app under *System Settings → Privacy & Security*.
  - **Windows**: Works out of the box with standard Python from python.org.

### 2. Install Dependencies

```bash
pip install -r requirements.txt
```

### 3. Run StepGuide Studio

```bash
python app.py
```

On Linux, you can also launch it via:

```bash
./launch.sh
```

---

## Building Standalone Executables

StepGuide Studio includes `StepGuideStudio.spec` and `build_installer.py` for PyInstaller builds on every platform:

```bash
# Build standalone executable for your current OS
python build_installer.py

# Build and create a distributable .zip / .tar.gz archive in dist/
python build_installer.py --archive
```

Platform outputs in `dist/`:
- **Windows**: `dist/StepGuideStudio.exe`
- **macOS**: `dist/StepGuide Studio.app`
- **Linux**: `dist/StepGuideStudio`

---

## Automated Releases (GitHub Actions)

The workflow in `.github/workflows/release.yml` automatically builds standalone binaries for **Windows**, **macOS**, and **Linux** on every push/PR and attaches release packages to GitHub Releases whenever a version tag (`v*`, e.g., `v1.0.0`) is pushed:

```bash
git tag v1.0.0
git push origin v1.0.0
```

---

## Project Structure

```text
StepGuideRecorder/
├── app.py                  # StepGuide Studio GUI, Floating Mini Bar & QuickAnnotateDialog
├── capture.py              # Global click/hotkey listener & Pillow annotation renderer
├── platform_hooks.py       # Cross-platform active window, window list & screen capture hooks
├── exporter.py             # PDF (LibreOffice + pure-Python fallback), DOCX, PPTX, HTML, MD exporters
├── assets/                 # App icons (logo.svg, logo.png, logo.ico)
├── StepGuideStudio.spec    # Cross-platform PyInstaller specification
├── build_installer.py      # Standalone binary & release archive builder
├── launch.sh               # Linux launcher script
├── requirements.txt        # Python dependencies
└── .github/workflows/
    └── release.yml         # Multi-OS CI/CD build & release pipeline
```
