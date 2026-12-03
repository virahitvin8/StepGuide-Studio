<div align="center">

<img src="assets/logo.png" alt="StepGuide Studio Logo" width="112" height="112" />

# StepGuide Studio

**Cross-platform desktop step-by-step guide recorder, visual annotation studio, and Screen-Studio-style walkthrough video editor.**

[![Build & Release](https://github.com/virahitvin8/StepGuide-Studio/actions/workflows/release.yml/badge.svg)](https://github.com/virahitvin8/StepGuide-Studio/actions/workflows/release.yml)
[![Latest Release](https://img.shields.io/github/v/release/virahitvin8/StepGuide-Studio?label=release&color=ef4444)](https://github.com/virahitvin8/StepGuide-Studio/releases/latest)
[![Platforms](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-0f172a)](#downloads)
[![Python](https://img.shields.io/badge/python-3.10%2B-2563eb)](#quick-start-from-source)

[Download Latest Release](https://github.com/virahitvin8/StepGuide-Studio/releases/latest) · [Web Showcase (`docs/index.html`)](docs/index.html) · [Watch Full Demo Video (`MP4`)](assets/demo_glimpse.mp4) · [Contributing](CONTRIBUTING.md)

</div>

---

## Glimpse in Action

<div align="center">

![StepGuide Studio Demo Glimpse](assets/demo_glimpse.gif)

*Capture clicks & lock onto target windows → Annotate immediately (`QuickAnnotateDialog`) → Customize speed (`0.5x`–`3.5x`) & smooth zoom (`VideoEditorDialog`) → Export standalone Word (`.docx`), PDF (`.pdf`), MP4, PPTX, HTML, or Markdown.*

</div>

---

## Downloads

Pre-built standalone executables (with bundled `ffmpeg` and zero external runtime dependencies) are published automatically on every release:

| Platform | Package | Notes |
| --- | --- | --- |
| **Windows (x64)** | [`StepGuideStudio-windows-x86_64.exe`](https://github.com/virahitvin8/StepGuide-Studio/releases/latest) | Standalone `.exe` — double-click to launch |
| **macOS (Apple Silicon / Intel)** | [`StepGuideStudio-macos.zip`](https://github.com/virahitvin8/StepGuide-Studio/releases/latest) | Unzip `StepGuide Studio.app` and grant Screen Recording + Accessibility permissions |
| **Linux (x86_64)** | [`StepGuideStudio-linux-x86_64.tar.gz`](https://github.com/virahitvin8/StepGuide-Studio/releases/latest) | Extract and run `./StepGuideStudio` |

---

## Key Features

### 1. Universal Capture & Target Window Lock
- **Record Every Click (Live Toggle)**: Automatically capture screenshots, cursor rings, active app names, and window titles on every click—or toggle click-capture off to trigger snaps manually.
- **Lock to Window / Tab**: Select any open window (or use **Lock Current**) so switching tabs or clicking outside your target never captures unintended steps.
- **Background Screen Video Recording**: Toggle **Record Video** ON to simultaneously record smooth screen frames in the background alongside your step markers, complete with animated pulsing block indicators in the Floating Mini Bar.
- **Global Hotkeys**:
  - `F8` — Clean full-screen snap (no cursor marker, no overlay)
  - `F9` — Snap with cursor marker
  - `F10` — Pause / Resume recording

### 2. Immediate Capture & Annotate (`QuickAnnotateDialog`)
- When **Annotate Immediately on Capture** is enabled (default ON), a focused modal opens right after each captured step with:
  - Interactive canvas supporting **Numbered Box**, **Box**, **Red Arrow**, **Number Badge**, **Callout Text**, **Blur / Redact**, **Crop**, and **Undo**.
  - **Step Title**, **Navigation Path**, and **Description** fields.
  - **Keep & Continue**, **Save Step As (PDF / Word / Image)...**, or **Discard**.

### 3. Screen-Studio-Style Video Editor (`VideoEditorDialog`)
- Launch via **Video Editor** in the topbar—or right from the post-save prompt after saving a Word/PDF guide.
- **Per-Segment Speed Ramping**: `0.5x`, `1x`, `1.5x`, `2x`, `2.5x`, `3x`, `3.5x` (or apply to all segments at once).
- **Smooth Cubic Ease-In-Out Zoom (`1.0x`–`2.5x`)**: Click anywhere on the live preview canvas to set the zoom focus target `(cx, cy)`.
- **Burned-In Step Overlays**: Toggle step annotations and lower-third step title banners, then export crisp **H.264 `.mp4`** or **`.gif`** using the bundled `imageio-ffmpeg` binary.

### 4. One-Click Word, PDF & Animated Block HTML Exports
- **Direct `Save Word (.docx)` & `Save PDF (.pdf)`**: Save standalone `.docx` or `.pdf` files anywhere with a single click—zero extra sidecar clutter.
- **Pure-Python PDF Engine (`fpdf2`) + LibreOffice**: Uses LibreOffice when available for maximum fidelity and falls back automatically to a built-in pure-Python PDF generator so crisp grey-card PDFs work everywhere without LibreOffice installed.
- **`Export All...`**: Generate **PDF**, **DOCX**, **PPTX**, **Markdown**, and an **Animated Block HTML Walkthrough** (`0.5x`–`3.5x` interactive player, step progress blocks, and keyboard navigation) in one click.
- **Themes**: **Grey Background** (default) and **Clean White**.

### 5. Built-In Self-Updater
- Checks GitHub Releases (`virahitvin8/StepGuide-Studio`) automatically on launch (toggleable via **Auto-update on launch** or manually via **Check Updates**), downloads the matching OS release asset, and swaps & relaunches cleanly.

---

## Quick Start (From Source)

### Prerequisites

- **Python 3.10+** with `tkinter`
  - **Ubuntu / Debian**: `sudo apt-get install python3-tk x11-utils scrot`
  - **macOS**: Grant **Screen Recording** and **Accessibility** permissions in *System Settings → Privacy & Security*.
  - **Windows**: Works out of the box with standard Python.

### Install & Run

```bash
git clone https://github.com/virahitvin8/StepGuide-Studio.git
cd StepGuide-Studio
pip install -r requirements.txt
python app.py
```

On Linux, you can also run:

```bash
./launch.sh
```

---

## Building Standalone Executables

Build a self-contained binary for your current OS using `StepGuideStudio.spec` and `build_installer.py`:

```bash
# Build standalone executable
python build_installer.py

# Build and package a distributable .zip / .tar.gz archive in dist/
python build_installer.py --archive
```

---

## Automated Releases (CI/CD)

Every push to `main`, `workflow_dispatch`, or `v*` tag triggers [`.github/workflows/release.yml`](.github/workflows/release.yml):
1. Injects the release version into `version.py`.
2. Verifies syntax and headless imports across **Ubuntu**, **macOS**, and **Windows**.
3. Builds `StepGuideStudio-windows-x86_64.exe`, `StepGuideStudio-macos.zip`, and `StepGuideStudio-linux-x86_64.tar.gz`.
4. Publishes all assets to [GitHub Releases](https://github.com/virahitvin8/StepGuide-Studio/releases/latest).

---

## Project Structure

```text
StepGuideRecorder/
├── app.py                  # StepGuide Studio GUI, Floating Mini Bar, QuickAnnotateDialog & VideoEditorDialog
├── capture.py              # Global click/hotkey listener & Pillow annotation renderer
├── platform_hooks.py       # Cross-platform active window, window list & screen capture hooks
├── video_engine.py         # Background screen video recorder & ffmpeg speed/zoom/annotation renderer
├── exporter.py             # PDF (LibreOffice + pure-Python fallback), DOCX, PPTX, animated HTML & MD exporters
├── version.py              # Application version & GitHub repository metadata
├── updater.py              # GitHub Releases self-updater & platform binary swapper
├── docs/
│   └── index.html          # Animated block-style web showcase
├── assets/
│   ├── logo.svg / .png / .ico
│   └── demo_glimpse.gif / .mp4
├── StepGuideStudio.spec    # Cross-platform PyInstaller specification
├── build_installer.py      # Standalone binary & release archive builder
├── launch.sh               # Linux launcher script
├── requirements.txt        # Python dependencies
├── CONTRIBUTING.md         # Contributor guide
└── .github/workflows/
    └── release.yml         # Multi-OS CI/CD build & release pipeline
```

---

## Contributing

Contributions are welcome! Please see [CONTRIBUTING.md](CONTRIBUTING.md) for development setup and guidelines.
