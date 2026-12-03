#!/usr/bin/env python3
"""Cross-platform build script for StepGuide Studio standalone binaries."""

from __future__ import annotations

import argparse
import platform
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SPEC_FILE = ROOT / "StepGuideStudio.spec"
DIST_DIR = ROOT / "dist"
BUILD_DIR = ROOT / "build"

REQUIRED_FILES = [
    ROOT / "app.py",
    ROOT / "capture.py",
    ROOT / "platform_hooks.py",
    ROOT / "video_engine.py",
    ROOT / "exporter.py",
    ROOT / "version.py",
    ROOT / "updater.py",
    ROOT / "assets" / "logo.png",
    ROOT / "assets" / "logo.ico",
    SPEC_FILE,
]


def check_prerequisites() -> None:
    missing = [str(p.relative_to(ROOT)) for p in REQUIRED_FILES if not p.exists()]
    if missing:
        raise FileNotFoundError(f"Missing required build files: {', '.join(missing)}")

    try:
        import PyInstaller  # noqa: F401
    except ImportError as exc:
        raise RuntimeError(
            "PyInstaller is not installed. Run: pip install -r requirements.txt"
        ) from exc


def run_pyinstaller(clean: bool = True) -> Path:
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm"]
    if clean:
        cmd.append("--clean")
    cmd.append(str(SPEC_FILE))

    print(f"[build] Running: {' '.join(cmd)}")
    subprocess.run(cmd, cwd=str(ROOT), check=True)

    system = platform.system()
    if system == "Windows":
        target = DIST_DIR / "StepGuideStudio.exe"
    elif system == "Darwin":
        target = DIST_DIR / "StepGuide Studio.app"
    else:
        target = DIST_DIR / "StepGuideStudio"

    if not target.exists():
        raise FileNotFoundError(f"Expected build artifact not found: {target}")
    return target


def package_artifact(target: Path) -> Path:
    system = platform.system().lower()
    arch = platform.machine().lower() or "x64"
    archive_stem = DIST_DIR / f"StepGuideStudio-{system}-{arch}"

    if platform.system() == "Linux":
        out = Path(
            shutil.make_archive(
                str(archive_stem),
                "gztar",
                root_dir=str(target.parent),
                base_dir=target.name,
            )
        )
    else:
        out = Path(
            shutil.make_archive(
                str(archive_stem),
                "zip",
                root_dir=str(target.parent),
                base_dir=target.name,
            )
        )
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Build standalone StepGuide Studio executable.")
    parser.add_argument("--no-clean", action="store_true", help="Skip PyInstaller --clean cache wipe.")
    parser.add_argument("--archive", action="store_true", help="Also create a .zip / .tar.gz release archive in dist/.")
    args = parser.parse_args()

    check_prerequisites()
    target = run_pyinstaller(clean=not args.no_clean)
    print(f"[build] Built artifact: {target}")

    if args.archive:
        archive_path = package_artifact(target)
        print(f"[build] Created archive: {archive_path}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
