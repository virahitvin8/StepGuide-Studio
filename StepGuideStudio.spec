# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for StepGuide Studio (Windows .exe, macOS .app, Linux binary)."""

import os
import sys
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

SPEC_DIR = os.path.abspath(SPECPATH)
IS_WIN = sys.platform == "win32"
IS_MAC = sys.platform == "darwin"

APP_VERSION = "1.0.0"
_version_file = os.path.join(SPEC_DIR, "version.py")
if os.path.exists(_version_file):
    _ns = {}
    with open(_version_file, "r", encoding="utf-8") as _vf:
        exec(_vf.read(), _ns)
    APP_VERSION = str(_ns.get("__version__", APP_VERSION))

datas = []
for rel_path, dest_dir in [
    (os.path.join("assets", "logo.png"), "assets"),
    (os.path.join("assets", "logo.ico"), "assets"),
    (os.path.join("assets", "logo.icns"), "assets"),
    (os.path.join("assets", "logo.svg"), "assets"),
]:
    abs_path = os.path.join(SPEC_DIR, rel_path)
    if os.path.exists(abs_path):
        datas.append((abs_path, dest_dir))

docs_dir = os.path.join(SPEC_DIR, "docs")
if os.path.isdir(docs_dir):
    datas.append((docs_dir, "docs"))

# Include python-docx / python-pptx default XML template packages & ffmpeg binary
datas += collect_data_files("docx")
datas += collect_data_files("pptx")
datas += collect_data_files("imageio_ffmpeg")
try:
    datas += collect_data_files("rapidocr_onnxruntime")
except Exception:
    pass

# python-docx / python-pptx resolve relative '../templates/*.xml' paths against __file__
# inside docx/parts, pptx/oxml, and pptx/shapes; ensure those dirs exist on disk in frozen builds.
_stub_dir = os.path.join(SPEC_DIR, "build", "_pkg_stubs")
os.makedirs(_stub_dir, exist_ok=True)
_stub_file = os.path.join(_stub_dir, ".keep")
if not os.path.exists(_stub_file):
    with open(_stub_file, "w", encoding="utf-8") as _sf:
        _sf.write("")
for _pkg_dir in (
    os.path.join("docx", "parts"),
    os.path.join("pptx", "oxml"),
    os.path.join("pptx", "shapes"),
):
    datas.append((_stub_file, _pkg_dir))

hiddenimports = [
    "app",
    "capture",
    "platform_hooks",
    "stylus_engine",
    "video_engine",
    "exporter",
    "version",
    "updater",
    "numpy",
    "imageio_ffmpeg",
    "PIL",
    "PIL.Image",
    "PIL.ImageTk",
    "PIL._tkinter_finder",
    "PIL._imagingtk",
    "PIL.ImageDraw",
    "PIL.ImageFont",
    "PIL.ImageFilter",
    "PIL.ImageOps",
    "tkinter",
    "tkinter.ttk",
    "tkinter.filedialog",
    "tkinter.messagebox",
    "tkinter.simpledialog",
    "docx",
    "pptx",
    "fpdf",
    "mss",
    "pynput",
]
hiddenimports += collect_submodules("pynput")
hiddenimports += collect_submodules("mss")
hiddenimports += collect_submodules("fpdf")
hiddenimports += collect_submodules("imageio_ffmpeg")
try:
    hiddenimports += collect_submodules("rapidocr_onnxruntime")
    hiddenimports += collect_submodules("onnxruntime")
except Exception:
    pass

if IS_WIN:
    hiddenimports += ["pynput.keyboard._win32", "pynput.mouse._win32"]
elif IS_MAC:
    hiddenimports += ["pynput.keyboard._darwin", "pynput.mouse._darwin"]
else:
    hiddenimports += ["pynput.keyboard._xorg", "pynput.mouse._xorg"]

a = Analysis(
    [os.path.join(SPEC_DIR, "app.py")],
    pathex=[SPEC_DIR],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

ico_path = os.path.join(SPEC_DIR, "assets", "logo.ico")
png_path = os.path.join(SPEC_DIR, "assets", "logo.png")
icns_path = os.path.join(SPEC_DIR, "assets", "logo.icns")

# macOS only honours a real .icns for the .app icon; a bare .png is ignored and the
# bundle ships with the generic application icon, so derive one from logo.png here.
if IS_MAC and os.path.exists(png_path) and not os.path.exists(icns_path):
    try:
        from PIL import Image

        Image.open(png_path).convert("RGBA").save(icns_path, format="ICNS")
        print("[spec] Generated macOS icon:", icns_path)
    except Exception as exc:  # pragma: no cover - build-time best effort
        print("[spec] Could not generate .icns:", exc)

win_icon = ico_path if (IS_WIN and os.path.exists(ico_path)) else None
mac_icon = icns_path if (IS_MAC and os.path.exists(icns_path)) else None

if IS_MAC:
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="StepGuideStudio",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.datas,
        strip=False,
        upx=False,
        upx_exclude=[],
        name="StepGuideStudio",
    )
    app = BUNDLE(
        coll,
        name="StepGuide Studio.app",
        icon=mac_icon,
        bundle_identifier="io.stepguidestudio.app",
        version=APP_VERSION,
        info_plist={
            "CFBundleDisplayName": "StepGuide Studio",
            "CFBundleShortVersionString": APP_VERSION,
            "NSHighResolutionCapable": True,
            "NSScreenCaptureUsageDescription": (
                "StepGuide Studio captures screenshots of your workflow to build step-by-step guides."
            ),
        },
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        [],
        name="StepGuideStudio",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
        icon=win_icon,
    )
