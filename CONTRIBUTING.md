# Contributing to StepGuide Studio

Thank you for your interest in contributing to **StepGuide Studio**! We welcome bug reports, feature improvements, cross-platform fixes, and documentation updates.

## Development Setup

1. Clone the repository:
   ```bash
   git clone https://github.com/virahitvin8/StepGuide-Studio.git
   cd StepGuide-Studio
   ```
2. Install Python 3.10+ (with Tkinter support) and dependencies:
   ```bash
   pip install -r requirements.txt
   ```
   - On Ubuntu/Debian:
     ```bash
     sudo apt-get install python3-tk x11-utils scrot xvfb
     ```
3. Launch the app from source:
   ```bash
   python app.py
   ```

## Architecture Overview

- `app.py` — Tkinter GUI (`StepGuideApp`), Floating Mini Bar, `QuickAnnotateDialog`, and `VideoEditorDialog`.
- `capture.py` — Cross-platform click/hotkey listener (`GlobalStepListener`) and Pillow annotation renderer.
- `platform_hooks.py` — OS window inspection (`get_active_window_info`, `list_open_windows`) and screen capture helpers.
- `video_engine.py` — Background screen frame recorder and ffmpeg-backed video renderer (speed ramping, smooth zoom, burned-in step annotations).
- `exporter.py` — Document and web exporters (`export_docx`, `export_pdf`, `export_pptx`, `export_html`, `export_markdown`).
- `version.py` & `updater.py` — Release version metadata and GitHub Releases self-updater.
- `docs/index.html` — Animated block-style project showcase website.
- `StepGuideStudio.spec` & `build_installer.py` — PyInstaller packaging for Windows, macOS, and Linux.

## Code Guidelines

- Keep all user-facing strings, defaults, and examples **100% universal** (no personal data or hard-coded domain boilerplate).
- Preserve cross-platform compatibility across **Windows, macOS, and Linux** (use pure-Python fallbacks where system tools like LibreOffice or `ffmpeg` on PATH may be absent).
- Test syntax and core modules before opening a pull request:
  ```bash
  python -m py_compile version.py updater.py platform_hooks.py capture.py video_engine.py exporter.py app.py build_installer.py
  ```

## Submitting Pull Requests

1. Fork the repository and create a feature branch from `main`.
2. Make focused commits with clear messages.
3. Verify your changes locally on your target OS (and headless Xvfb if on Linux).
4. Open a pull request describing what changed and how you verified it.

## Contributors

Everyone who built and shipped this repo:

<table>
  <tr>
    <td align="center" valign="top">
      <a href="https://github.com/virahitvin8"><img src="assets/contributors/people/virahitvin8.png" alt="virahitvin8" width="72" height="72" /></a>
      <br/><b>virahitvin8</b>
      <br/><sub>Creator &amp; maintainer</sub>
    </td>
  </tr>
</table>

Built with a little help from these tools and workflows:

<table>
  <tr>
    <td align="center" valign="top"><img src="assets/contributors/freebuff.svg" alt="Freebuff" height="40" /></td>
    <td align="center" valign="top"><img src="assets/contributors/claude-code.svg" alt="Claude Code" height="40" /></td>
    <td align="center" valign="top"><img src="assets/contributors/antigravity.svg" alt="Antigravity" height="40" /></td>
    <td align="center" valign="top"><img src="assets/contributors/vibe-coding.svg" alt="Vibe coding" height="40" /></td>
  </tr>
  <tr>
    <td align="center" valign="top"><sub>Agentic coding for the build,<br/>packaging and CI fixes</sub></td>
    <td align="center" valign="top"><sub>Code review and debugging<br/>of the release pipeline</sub></td>
    <td align="center" valign="top"><sub>Pairing on desktop icons<br/>and the cross-OS builds</sub></td>
    <td align="center" valign="top"><sub>Fast exploratory iteration<br/>on features and docs</sub></td>
  </tr>
</table>
