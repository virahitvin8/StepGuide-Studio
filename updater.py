"""Cross-platform self-updater checking GitHub Releases and staging binary or git updates."""

from __future__ import annotations

import inspect
import json
import os
import platform
import re
import shlex
import shutil
import stat
import subprocess
import sys
import tarfile
import tempfile
import urllib.request
import zipfile
from pathlib import Path
from typing import Callable, Optional

from version import GITHUB_REPO, __version__

APP_DIR = Path(__file__).resolve().parent


def is_frozen() -> bool:
    """Return True when running from a packaged PyInstaller executable."""
    return bool(getattr(sys, "frozen", False))


def is_appimage() -> bool:
    """Return True when running inside a Linux AppImage bundle."""
    return bool(os.environ.get("APPIMAGE"))


def parse_version(v: str) -> tuple[int, ...]:
    """Parse a semantic version string like 'v1.0.12' or '1.0.12' into a tuple of ints."""
    raw = str(v or "").strip()
    if raw[:1].lower() == "v":
        raw = raw[1:].strip()
    parts: list[int] = []
    for token in raw.split("."):
        match = re.match(r"^(\d+)", token.strip())
        if not match:
            break
        parts.append(int(match.group(1)))
    return tuple(parts) if parts else (0,)


def is_newer_version(remote_version: str, local_version: str = __version__) -> bool:
    """Return True if remote_version is strictly newer than local_version."""
    r_parts = parse_version(remote_version)
    l_parts = parse_version(local_version)
    width = max(len(r_parts), len(l_parts))
    r_norm = r_parts + (0,) * (width - len(r_parts))
    l_norm = l_parts + (0,) * (width - len(l_parts))
    return r_norm > l_norm


def _emit_progress(
    progress_cb: Optional[Callable[..., None]],
    message: str,
    downloaded: int = 0,
    total: int = 0,
) -> None:
    """Invoke progress_cb flexibly whether it accepts (msg), (done, total), or (done, total, msg)."""
    if not progress_cb:
        return
    try:
        params = [
            p
            for p in inspect.signature(progress_cb).parameters.values()
            if p.kind in (p.POSITIONAL_ONLY, p.POSITIONAL_OR_KEYWORD)
        ]
        has_varargs = any(
            p.kind == p.VAR_POSITIONAL for p in inspect.signature(progress_cb).parameters.values()
        )
        if has_varargs or len(params) == 1:
            progress_cb(message)
        elif len(params) == 2:
            progress_cb(downloaded, total)
        else:
            progress_cb(downloaded, total, message)
    except Exception:
        pass


def _arch_aliases(machine: str) -> tuple[str, ...]:
    m = machine.lower()
    if m in ("x86_64", "amd64", "x64"):
        return ("x86_64", "amd64", "x64")
    if m in ("aarch64", "arm64"):
        return ("arm64", "aarch64")
    return (m,) if m else ()


def select_asset_for_platform(
    assets: list[dict],
    system_name: Optional[str] = None,
    machine: Optional[str] = None,
    prefer_appimage: Optional[bool] = None,
) -> Optional[dict]:
    """Select the best matching release asset dict for the current OS and architecture."""
    if not assets:
        return None

    sys_name = (system_name or platform.system()).lower()
    arch_tags = _arch_aliases(machine or platform.machine())
    want_appimage = is_appimage() if prefer_appimage is None else bool(prefer_appimage)

    def _arch_score(name: str) -> int:
        low = name.lower()
        return 1 if any(a in low for a in arch_tags) else 0

    candidates: list[tuple[int, dict]] = []
    for asset in assets:
        name = str(asset.get("name") or "")
        url = str(asset.get("browser_download_url") or "")
        if not name or not url:
            continue
        low = name.lower()
        if low.endswith((".sha256", ".sig", ".asc", ".txt", ".json")):
            continue

        if sys_name == "windows" or sys_name.startswith("win"):
            if low.endswith(".exe"):
                candidates.append((100 + _arch_score(low), asset))
            elif ("-windows" in low or "windows" in low) and low.endswith(".zip"):
                candidates.append((80 + _arch_score(low), asset))
        elif sys_name == "darwin" or sys_name.startswith("mac"):
            if ("-macos" in low or "macos" in low or "darwin" in low) and low.endswith(".zip"):
                candidates.append((100 + _arch_score(low), asset))
            elif ("-macos" in low or "macos" in low or "darwin" in low) and low.endswith(".dmg"):
                candidates.append((80 + _arch_score(low), asset))
        elif sys_name == "linux":
            if low.endswith(".appimage"):
                base_score = 120 if want_appimage else 90
                candidates.append((base_score + _arch_score(low), asset))
            elif ("-linux" in low or "linux" in low) and low.endswith((".tar.gz", ".tgz")):
                candidates.append((100 + _arch_score(low), asset))
            elif ("-linux" in low or "linux" in low) and low.endswith(".zip"):
                candidates.append((85 + _arch_score(low), asset))
            elif (
                ("linux" in low or low == "stepguidestudio")
                and "." not in low
                and not low.endswith((".exe", ".dmg"))
            ):
                candidates.append((70 + _arch_score(low), asset))

    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0], reverse=True)
    return candidates[0][1]


def check_for_updates(
    timeout: float = 5.0,
    current_version: Optional[str] = None,
    repo: Optional[str] = None,
) -> Optional[dict]:
    """Query GitHub Releases for a newer release matching the current OS/arch."""
    local_ver = current_version or __version__
    target_repo = repo or GITHUB_REPO
    api_url = f"https://api.github.com/repos/{target_repo}/releases/latest"

    req = urllib.request.Request(
        api_url,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": f"StepGuide-Studio/{local_ver}",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if getattr(resp, "status", 200) >= 400:
                return None
            payload = json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None

    if not isinstance(payload, dict):
        return None
    if payload.get("draft") or payload.get("prerelease"):
        return None

    tag = str(payload.get("tag_name") or "").strip()
    if not tag or not is_newer_version(tag, local_ver):
        return None

    asset = select_asset_for_platform(payload.get("assets") or [])
    if not asset:
        return None

    return {
        "version": tag,
        "asset_name": str(asset.get("name") or ""),
        "download_url": str(asset.get("browser_download_url") or ""),
        "notes": str(payload.get("body") or ""),
        "html_url": str(payload.get("html_url") or ""),
    }


def _safe_extract_tar(archive_path: Path, dest_dir: Path) -> None:
    dest_resolved = dest_dir.resolve()
    with tarfile.open(archive_path, "r:gz") as tf:
        for member in tf.getmembers():
            target = (dest_dir / member.name).resolve()
            if not str(target).startswith(str(dest_resolved) + os.sep) and target != dest_resolved:
                raise ValueError(f"Unsafe tar entry path: {member.name}")
        extract_kwargs = {"filter": "data"} if "filter" in inspect.signature(tf.extractall).parameters else {}
        tf.extractall(dest_dir, **extract_kwargs)


def _safe_extract_zip(archive_path: Path, dest_dir: Path) -> None:
    dest_resolved = dest_dir.resolve()
    with zipfile.ZipFile(archive_path, "r") as zf:
        for info in zf.infolist():
            target = (dest_dir / info.filename).resolve()
            if not str(target).startswith(str(dest_resolved) + os.sep) and target != dest_resolved:
                raise ValueError(f"Unsafe zip entry path: {info.filename}")
        zf.extractall(dest_dir)


def _locate_extracted_payload(extract_dir: Path, system_name: str) -> Path:
    """Find the updated executable or macOS .app bundle inside an extracted release archive."""
    sys_low = system_name.lower()
    if sys_low == "darwin":
        apps = sorted(extract_dir.rglob("*.app"))
        if apps:
            return apps[0]

    if sys_low == "windows":
        exes = sorted(extract_dir.rglob("*.exe"))
        for exe in exes:
            if "stepguide" in exe.name.lower():
                return exe
        if exes:
            return exes[0]

    # Linux or generic binary fallback
    candidates: list[Path] = []
    for path in extract_dir.rglob("*"):
        if not path.is_file():
            continue
        low = path.name.lower()
        if "stepguide" in low and not low.endswith((".txt", ".md", ".json", ".py", ".sh", ".bat")):
            candidates.append(path)
    if candidates:
        candidates.sort(key=lambda p: p.stat().st_size, reverse=True)
        return candidates[0]

    files = [p for p in extract_dir.rglob("*") if p.is_file()]
    if not files:
        raise FileNotFoundError("Downloaded archive contained no executable payload.")
    files.sort(key=lambda p: p.stat().st_size, reverse=True)
    return files[0]


def resolve_install_target(current_executable: Path, new_payload: Path, system_name: str) -> Path:
    """Resolve the destination path to replace (handling macOS .app bundles cleanly)."""
    if (
        system_name.lower() == "darwin"
        and new_payload.suffix.lower() == ".app"
        and current_executable.parent.name == "MacOS"
        and current_executable.parent.parent.name == "Contents"
        and current_executable.parents[2].suffix.lower() == ".app"
    ):
        return current_executable.parents[2]
    return current_executable


def build_swapper_script(
    pid: int,
    new_payload: Path,
    install_target: Path,
    stage_dir: Path,
    system_name: Optional[str] = None,
    auto_relaunch: bool = True,
) -> tuple[Path, str]:
    """Generate a detached OS swapper script (.bat on Windows, .sh on Linux/macOS)."""
    sys_low = (system_name or platform.system()).lower()
    if sys_low == "windows" or sys_low.startswith("win"):
        script_path = stage_dir / "apply_update.bat"
        relaunch_line = f'start "" "{install_target}"' if auto_relaunch else ""
        content = "\r\n".join(
            [
                "@echo off",
                "setlocal",
                f"set PID={pid}",
                "set /a TRIES=0",
                ":wait_loop",
                'tasklist /FI "PID eq %PID%" 2>NUL | find /I "%PID%" >NUL',
                "if errorlevel 1 goto do_swap",
                "set /a TRIES+=1",
                "if %TRIES% GEQ 45 goto do_swap",
                "ping -n 2 127.0.0.1 >NUL",
                "goto wait_loop",
                ":do_swap",
                f'move /Y "{new_payload}" "{install_target}"',
                relaunch_line,
                f'rmdir /S /Q "{stage_dir}" 2>NUL',
                "endlocal",
                "",
            ]
        )
        return script_path, content

    script_path = stage_dir / "apply_update.sh"
    q_new = shlex.quote(str(new_payload))
    q_target = shlex.quote(str(install_target))
    q_stage = shlex.quote(str(stage_dir))

    if sys_low == "darwin" and install_target.suffix.lower() == ".app":
        swap_cmd = f"rm -rf {q_target} && mv -f {q_new} {q_target}"
        relaunch_cmd = f"open -n {q_target} >/dev/null 2>&1 &" if auto_relaunch else ""
    else:
        swap_cmd = f"mv -f {q_new} {q_target} && chmod +x {q_target}"
        relaunch_cmd = f"nohup {q_target} >/dev/null 2>&1 &" if auto_relaunch else ""

    content = "\n".join(
        [
            "#!/usr/bin/env bash",
            "set -e",
            f"PID={pid}",
            "TRIES=0",
            'while kill -0 "$PID" 2>/dev/null; do',
            "  TRIES=$((TRIES + 1))",
            '  if [ "$TRIES" -ge 100 ]; then break; fi',
            "  sleep 0.3",
            "done",
            swap_cmd,
            relaunch_cmd,
            f"rm -rf {q_stage}",
            "",
        ]
    )
    return script_path, content


def _launch_detached_script(script_path: Path, system_name: str) -> None:
    sys_low = system_name.lower()
    if sys_low == "windows" or sys_low.startswith("win"):
        flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200) | getattr(
            subprocess, "DETACHED_PROCESS", 0x00000008
        )
        subprocess.Popen(
            ["cmd.exe", "/c", str(script_path)],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=flags,
            close_fds=True,
        )
        return

    mode = script_path.stat().st_mode
    script_path.chmod(mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
    subprocess.Popen(
        ["/bin/sh", str(script_path)],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,
        close_fds=True,
    )


def _download_file(
    url: str,
    dest_path: Path,
    progress_cb: Optional[Callable[..., None]] = None,
    timeout: float = 60.0,
) -> None:
    req = urllib.request.Request(
        url,
        headers={"User-Agent": f"StepGuide-Studio/{__version__}"},
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        total = int(resp.headers.get("Content-Length") or 0)
        downloaded = 0
        with open(dest_path, "wb") as fh:
            while True:
                chunk = resp.read(65536)
                if not chunk:
                    break
                fh.write(chunk)
                downloaded += len(chunk)
                if total > 0:
                    pct = int((downloaded / total) * 100)
                    _emit_progress(progress_cb, f"Downloading update... {pct}%", downloaded, total)
                else:
                    _emit_progress(
                        progress_cb,
                        f"Downloading update... {downloaded // 1024} KB",
                        downloaded,
                        0,
                    )


def download_and_apply_update(
    update_info: dict,
    progress_cb: Optional[Callable[..., None]] = None,
    auto_relaunch: bool = True,
    on_exit: Optional[Callable[[], None]] = None,
    should_abort: Optional[Callable[[], bool]] = None,
) -> tuple[bool, str]:
    """Download and stage a binary self-update (frozen) or pull updates from git (source)."""
    version_label = str(update_info.get("version") or "").strip()

    if is_frozen():
        download_url = str(update_info.get("download_url") or "").strip()
        asset_name = str(update_info.get("asset_name") or "").strip() or "StepGuideStudio_update"
        if not download_url:
            return False, "No compatible binary download URL found for this platform."

        stage_dir = Path(tempfile.mkdtemp(prefix="stepguide_update_"))
        try:
            archive_path = stage_dir / os.path.basename(asset_name)
            _emit_progress(progress_cb, f"Downloading {asset_name}...", 0, 0)
            _download_file(download_url, archive_path, progress_cb=progress_cb)

            low_name = archive_path.name.lower()
            sys_name = platform.system()
            if low_name.endswith((".tar.gz", ".tgz")):
                _emit_progress(progress_cb, "Extracting update archive...", 100, 100)
                extract_dir = stage_dir / "extracted"
                extract_dir.mkdir(parents=True, exist_ok=True)
                _safe_extract_tar(archive_path, extract_dir)
                new_payload = _locate_extracted_payload(extract_dir, sys_name)
            elif low_name.endswith(".zip"):
                _emit_progress(progress_cb, "Extracting update archive...", 100, 100)
                extract_dir = stage_dir / "extracted"
                extract_dir.mkdir(parents=True, exist_ok=True)
                _safe_extract_zip(archive_path, extract_dir)
                new_payload = _locate_extracted_payload(extract_dir, sys_name)
            else:
                new_payload = archive_path

            current_exe = Path(os.environ["APPIMAGE"]).resolve() if is_appimage() else Path(sys.executable).resolve()
            install_target = resolve_install_target(current_exe, new_payload, sys_name)
            script_path, script_text = build_swapper_script(
                pid=os.getpid(),
                new_payload=new_payload,
                install_target=install_target,
                stage_dir=stage_dir,
                system_name=sys_name,
                auto_relaunch=auto_relaunch,
            )
            script_path.write_text(script_text, encoding="utf-8")
            if should_abort and should_abort():
                shutil.rmtree(stage_dir, ignore_errors=True)
                return False, "Update postponed while recording or editing steps."
            _emit_progress(progress_cb, "Applying update and restarting...", 100, 100)
            _launch_detached_script(script_path, sys_name)
            if on_exit:
                on_exit()
            return True, f"Update {version_label} staged. Restarting StepGuide Studio..."
        except Exception as exc:
            shutil.rmtree(stage_dir, ignore_errors=True)
            return False, f"Update failed: {exc}"

    # Running from source checkout
    git_dir = APP_DIR / ".git"
    if git_dir.exists() and shutil.which("git"):
        _emit_progress(progress_cb, "Pulling latest updates from GitHub...", 0, 0)
        try:
            before = subprocess.run(
                ["git", "rev-parse", "HEAD"],
                cwd=str(APP_DIR),
                capture_output=True,
                text=True,
                timeout=10,
            )
            proc = subprocess.run(
                ["git", "pull", "--ff-only"],
                cwd=str(APP_DIR),
                capture_output=True,
                text=True,
                timeout=30,
            )
            if proc.returncode == 0:
                after = subprocess.run(
                    ["git", "rev-parse", "HEAD"],
                    cwd=str(APP_DIR),
                    capture_output=True,
                    text=True,
                    timeout=10,
                )
                if before.returncode == 0 and after.returncode == 0 and before.stdout.strip() == after.stdout.strip():
                    return False, f"Git checkout is already up to date (release {version_label})."
                _emit_progress(progress_cb, "Updated from GitHub.", 100, 100)
                return True, "Updated from GitHub. Please restart."
            err = (proc.stderr or proc.stdout or "git pull failed").strip()
            return False, f"Git update failed: {err}"
        except Exception as exc:
            return False, f"Git update failed: {exc}"

    fallback_url = str(update_info.get("html_url") or update_info.get("download_url") or "")
    return False, (
        f"Update {version_label} is available"
        + (f" at {fallback_url}" if fallback_url else "")
        + ". Please download the latest release."
    )
