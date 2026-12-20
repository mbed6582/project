# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path


def _load_json(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def _safe_rmtree(path: Path) -> None:
    if not path.exists():
        return

    def _onerror(func, p, _exc):
        try:
            os.chmod(p, 0o700)
        except Exception:
            pass
        func(p)

    shutil.rmtree(path, onerror=_onerror)


def _check_source(src_dir: Path, rel: str, label: str) -> Path:
    p = src_dir / rel
    if not p.exists():
        raise FileNotFoundError(f"{label} source not found: {p}")
    return p


def _resolve_text_viewer_source(src_dir: Path, sources: dict) -> Path:
    primary = sources.get("text_viewer", "conflict_viewer_excel_release.py")
    fallback = sources.get("text_viewer_fallback", "conflict_viewer_text_release.py")

    primary_path = src_dir / primary
    if primary_path.exists():
        return primary_path

    fallback_path = src_dir / fallback
    if fallback_path.exists():
        print(f"[WARN] text_viewer source not found: {primary_path.name}")
        print(f"[WARN] fallback text_viewer source used: {fallback_path.name}")
        return fallback_path

    raise FileNotFoundError(
        "Text ConflictViewer source not found. "
        f"Checked: {primary_path.name}, {fallback_path.name}"
    )


def _run(cmd: list[str], cwd: Path) -> None:
    print("")
    print("[RUN] " + subprocess.list2cmdline(cmd) if os.name == "nt" else "[RUN] " + " ".join(cmd))
    subprocess.run(cmd, cwd=str(cwd), check=True)


def _build_one(
    *,
    src_dir: Path,
    release_dir: Path,
    work_root: Path,
    source_path: Path,
    exe_name: str,
    windowed: bool,
) -> None:
    work_path = work_root / "work" / exe_name
    spec_path = work_root / "spec" / exe_name

    _safe_rmtree(work_path)
    _safe_rmtree(spec_path)
    work_path.mkdir(parents=True, exist_ok=True)
    spec_path.mkdir(parents=True, exist_ok=True)
    release_dir.mkdir(parents=True, exist_ok=True)

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--name",
        exe_name,
        "--distpath",
        str(release_dir),
        "--workpath",
        str(work_path),
        "--specpath",
        str(spec_path),
    ]

    if windowed:
        cmd.append("--windowed")
    else:
        cmd.append("--console")

    cmd.append(str(source_path))

    _run(cmd, cwd=src_dir)

    exe_path = release_dir / (exe_name + (".exe" if os.name == "nt" else ""))
    if not exe_path.exists():
        raise RuntimeError(f"Build output not found: {exe_path}")

    print(f"[OK] built: {exe_path}")


def _write_manifest(release_dir: Path, profile: dict, built_items: list[tuple[str, Path]]) -> None:
    lines = []
    lines.append("MergeTool Excel release manifest")
    lines.append(f"created_at={time.strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"release_name={profile.get('release_name')}")
    lines.append("")
    lines.append("[exe]")
    for label, path in built_items:
        size = path.stat().st_size if path.exists() else 0
        lines.append(f"{label}={path.name} size={size}")
    lines.append("")
    lines.append("[notes]")
    for note in profile.get("notes", []):
        lines.append(f"- {note}")
    lines.append("")
    lines.append("[important]")
    lines.append("- ConflictViewer.exe is the text conflict viewer.")
    lines.append("- ExcelDiffViewer.exe is the Excel diff/conflict viewer.")
    lines.append("- Do not create either viewer by copying the other exe.")
    (release_dir / "manifest.txt").write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--profile", default="release_profile_current_excel_4exe.json")
    ap.add_argument("--no-clean-release", action="store_true")
    args = ap.parse_args()

    src_dir = Path(__file__).resolve().parent
    profile_path = (src_dir / args.profile).resolve()
    if not profile_path.exists():
        raise FileNotFoundError(f"profile not found: {profile_path}")

    profile = _load_json(profile_path)
    sources = profile.get("sources", {})
    outputs = profile.get("outputs", {})
    build = profile.get("build", {})

    release_name = profile.get("release_name", "MergeToolExcel_V28_Fix8B")
    release_root = (src_dir / build.get("release_root", "../release")).resolve()
    release_dir = release_root / release_name
    work_root = src_dir / build.get("build_src_dir", "_exe_build_src_excel_4exe")

    gui_src = _check_source(src_dir, sources.get("gui", "merge_gui_excel_release.py"), "GUI")
    main_src = _check_source(src_dir, sources.get("main", "merge_main_excel_release.py"), "Main")
    text_viewer_src = _resolve_text_viewer_source(src_dir, sources)
    excel_viewer_src = _check_source(src_dir, sources.get("excel_viewer", "excel_diff_viewer_release.py"), "ExcelDiffViewer")

    gui_exe = outputs.get("gui_exe", "MergeToolGUI")
    main_exe = outputs.get("main_exe", "merge_main_excel_release")
    text_viewer_exe = outputs.get("text_viewer_exe", "ConflictViewer")
    excel_viewer_exe = outputs.get("excel_viewer_exe", "ExcelDiffViewer")

    print("[INFO] Excel 4-exe release build")
    print(f"[INFO] source dir : {src_dir}")
    print(f"[INFO] release dir: {release_dir}")
    print("[INFO] build targets:")
    print(f"  GUI          : {gui_src.name} -> {gui_exe}.exe")
    print(f"  Main         : {main_src.name} -> {main_exe}.exe")
    print(f"  Text Viewer  : {text_viewer_src.name} -> {text_viewer_exe}.exe")
    print(f"  Excel Viewer : {excel_viewer_src.name} -> {excel_viewer_exe}.exe")

    if release_dir.exists() and not args.no_clean_release:
        print(f"[INFO] clean release dir: {release_dir}")
        _safe_rmtree(release_dir)

    _safe_rmtree(work_root)
    work_root.mkdir(parents=True, exist_ok=True)
    release_dir.mkdir(parents=True, exist_ok=True)

    built: list[tuple[str, Path]] = []

    _build_one(
        src_dir=src_dir,
        release_dir=release_dir,
        work_root=work_root,
        source_path=gui_src,
        exe_name=gui_exe,
        windowed=True,
    )
    built.append(("gui", release_dir / f"{gui_exe}.exe"))

    _build_one(
        src_dir=src_dir,
        release_dir=release_dir,
        work_root=work_root,
        source_path=main_src,
        exe_name=main_exe,
        windowed=False,
    )
    built.append(("main", release_dir / f"{main_exe}.exe"))

    _build_one(
        src_dir=src_dir,
        release_dir=release_dir,
        work_root=work_root,
        source_path=text_viewer_src,
        exe_name=text_viewer_exe,
        windowed=True,
    )
    built.append(("text_viewer", release_dir / f"{text_viewer_exe}.exe"))

    _build_one(
        src_dir=src_dir,
        release_dir=release_dir,
        work_root=work_root,
        source_path=excel_viewer_src,
        exe_name=excel_viewer_exe,
        windowed=True,
    )
    built.append(("excel_viewer", release_dir / f"{excel_viewer_exe}.exe"))

    # Keep the profile used for traceability.
    shutil.copy2(profile_path, release_dir / "release_profile_used.json")
    _write_manifest(release_dir, profile, built)

    print("")
    print("[DONE] Excel 4-exe release build completed.")
    print(f"[DONE] release: {release_dir}")
    print("")
    print("Expected files:")
    for _, p in built:
        print(f"  - {p.name} {'OK' if p.exists() else 'MISSING'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
