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
    ROOT / "stylus_engine.py",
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
        import stat
        import tarfile

        bundle_dir = BUILD_DIR / "linux_bundle"
        if bundle_dir.exists():
            shutil.rmtree(bundle_dir)
        bundle_dir.mkdir(parents=True, exist_ok=True)

        bin_dest = bundle_dir / "StepGuideStudio"
        shutil.copy2(target, bin_dest)
        bin_dest.chmod(bin_dest.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)

        shutil.copy2(ROOT / "assets" / "logo.png", bundle_dir / "logo.png")

        desktop_file = bundle_dir / "StepGuideStudio.desktop"
        desktop_file.write_text(
            "\n".join(
                [
                    "[Desktop Entry]",
                    "Type=Application",
                    "Name=StepGuide Studio",
                    "GenericName=Desktop Step-by-Step Guide Recorder",
                    "Comment=Capture clicks and screenshots into annotated PDF, DOCX, HTML, and MP4 step-by-step guides",
                    "Exec=StepGuideStudio",
                    "Icon=stepguide-studio",
                    "Terminal=false",
                    "Categories=Office;Utility;Documentation;",
                    "StartupNotify=true",
                    "StartupWMClass=StepGuideStudio",
                    "",
                ]
            ),
            encoding="utf-8",
        )

        install_sh = bundle_dir / "install.sh"
        install_sh.write_text(
            "\n".join(
                [
                    "#!/usr/bin/env bash",
                    "set -euo pipefail",
                    'SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"',
                    'mkdir -p "$HOME/.local/bin" "$HOME/.local/share/applications" "$HOME/.local/share/icons/hicolor/256x256/apps"',
                    'install -m 755 "$SCRIPT_DIR/StepGuideStudio" "$HOME/.local/bin/StepGuideStudio"',
                    'install -m 644 "$SCRIPT_DIR/logo.png" "$HOME/.local/share/icons/hicolor/256x256/apps/stepguide-studio.png"',
                    'sed "s|^Exec=.*|Exec=$HOME/.local/bin/StepGuideStudio|" "$SCRIPT_DIR/StepGuideStudio.desktop" > "$HOME/.local/share/applications/stepguide-studio.desktop"',
                    'chmod 644 "$HOME/.local/share/applications/stepguide-studio.desktop"',
                    'command -v update-desktop-database >/dev/null 2>&1 && update-desktop-database "$HOME/.local/share/applications" || true',
                    'echo "Installed StepGuide Studio to $HOME/.local/bin/StepGuideStudio"',
                    "",
                ]
            ),
            encoding="utf-8",
        )
        install_sh.chmod(install_sh.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)

        out = Path(f"{archive_stem}.tar.gz")
        with tarfile.open(out, "w:gz") as tf:
            for item in sorted(bundle_dir.iterdir()):
                tf.add(item, arcname=item.name)
        return out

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
