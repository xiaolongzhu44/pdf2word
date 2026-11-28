"""Build script for packaging PDF2Word into a standalone Windows executable.

Usage examples:
    python packaging/build_exe.py
    python packaging/build_exe.py --install-deps
    python packaging/build_exe.py --no-install-deps --skip-tests
    python packaging/build_exe.py --skip-tests --console
    python packaging/build_exe.py --onedir
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path
from typing import Optional, Sequence

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SPEC_FILE = PROJECT_ROOT / "packaging" / "pdf2word.spec"
MIN_PYTHON = (3, 10)
CORE_BUILD_MODULES = ("pdf2word", "fitz", "docx", "PIL", "PyInstaller")


def _format_size(num_bytes: int) -> str:
    """Format byte size into a human-readable string."""
    size = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024.0 or unit == "GB":
            return f"{size:.2f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024.0
    return f"{num_bytes} B"


def _run_step(
    cmd: list[str],
    *,
    label: str,
    cwd: Path,
    env: Optional[dict[str, str]] = None,
) -> int:
    """Execute a subprocess build step and stream its output directly."""
    print(f"\n==> {label}")
    print(f"    Command: {' '.join(cmd)}")
    completed = subprocess.run(cmd, cwd=str(cwd), env=env)
    return int(completed.returncode)


def build_parser() -> argparse.ArgumentParser:
    """Build CLI argument parser for ``build_exe.py``."""
    parser = argparse.ArgumentParser(
        prog="build_exe.py",
        description="Build standalone Windows PDF2Word.exe via PyInstaller.",
    )
    parser.add_argument(
        "--skip-tests",
        action="store_true",
        help="Skip running pytest before building the executable.",
    )
    parser.add_argument(
        "--console",
        action="store_true",
        help="Enable console window (sets PDF2WORD_CONSOLE=1) for CLI output/debugging.",
    )
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument(
        "--onefile",
        dest="onefile",
        action="store_true",
        default=True,
        help="Build a single standalone PDF2Word.exe file (default).",
    )
    mode_group.add_argument(
        "--onedir",
        dest="onefile",
        action="store_false",
        help="Build a directory distribution under dist/PDF2Word/.",
    )
    deps_group = parser.add_mutually_exclusive_group()
    deps_group.add_argument(
        "--install-deps",
        action="store_true",
        help='Force running pip install -e ".[dev,packaging]" before building.',
    )
    deps_group.add_argument(
        "--no-install-deps",
        action="store_true",
        help="Disable automatic pip installation when required dependencies are missing.",
    )
    return parser


def _configure_stdio() -> None:
    """Prevent UnicodeEncodeError on non-UTF-8 Windows consoles."""
    for stream in (sys.stdout, sys.stderr):
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(errors="replace")
            except Exception:
                pass


def _check_python_version() -> bool:
    if sys.version_info < MIN_PYTHON:
        cur = f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}"
        req = f"{MIN_PYTHON[0]}.{MIN_PYTHON[1]}"
        print(
            f"[ERROR] Python >= {req} is required, but found Python {cur}.\n"
            f"[错误] 需要 Python >= {req}，当前版本为 {cur}。",
            file=sys.stderr,
        )
        return False
    return True


def _check_module_available(module_name: str) -> bool:
    probe = subprocess.run(
        [sys.executable, "-c", f"import {module_name}"],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    return probe.returncode == 0


def _find_missing_modules(include_pytest: bool) -> list[str]:
    """Return required build/runtime modules not currently importable."""
    required = list(CORE_BUILD_MODULES)
    if include_pytest:
        required.append("pytest")
    return [mod for mod in required if not _check_module_available(mod)]


def main(argv: Optional[Sequence[str]] = None) -> int:
    """Run the PDF2Word executable build pipeline."""
    _configure_stdio()
    parser = build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    if not _check_python_version():
        return 1

    os.chdir(PROJECT_ROOT)
    print("=" * 64)
    print("  PDF2Word Windows Executable Builder / Windows EXE 打包工具")
    print(f"  Project Root : {PROJECT_ROOT}")
    print(f"  Python       : {sys.executable} ({sys.version.split()[0]})")
    print(f"  Mode         : {'onefile (单文件)' if args.onefile else 'onedir (文件夹)'}")
    print(f"  Console      : {'ON (控制台模式)' if args.console else 'OFF (桌面窗口模式)'}")
    print("=" * 64)

    if not SPEC_FILE.is_file():
        print(f"[ERROR] PyInstaller spec file not found: {SPEC_FILE}", file=sys.stderr)
        return 1

    # Step 1: Ensure dependencies are installed (auto-install when missing unless --no-install-deps)
    missing_modules = _find_missing_modules(include_pytest=not args.skip_tests)
    if args.install_deps or (missing_modules and not args.no_install_deps):
        if args.install_deps:
            install_label = "Installing/updating dependencies (安装/更新依赖与打包工具)"
        else:
            missing_str = ", ".join(missing_modules)
            print(
                f"\n[INFO] Missing required dependencies detected: {missing_str}\n"
                f"[提示] 检测到缺少依赖 ({missing_str})，正在自动安装..."
            )
            install_label = "Auto-installing missing dependencies (自动安装缺失依赖)"

        rc = _run_step(
            [sys.executable, "-m", "pip", "install", "-e", ".[dev,packaging]"],
            label=install_label,
            cwd=PROJECT_ROOT,
        )
        if rc != 0:
            print("[ERROR] Dependency installation failed / 依赖安装失败。", file=sys.stderr)
            return rc

    # Step 2: Optional test suite run
    if not args.skip_tests:
        if not _check_module_available("pytest"):
            print(
                "[ERROR] pytest is not installed. Re-run without --no-install-deps, "
                "pass --install-deps, or use --skip-tests.\n"
                "[错误] 未安装 pytest，请移除 --no-install-deps 以自动安装，或使用 --skip-tests 跳过测试。",
                file=sys.stderr,
            )
            return 1
        rc = _run_step(
            [sys.executable, "-m", "pytest"],
            label="Running test suite (运行 pytest 测试)",
            cwd=PROJECT_ROOT,
        )
        if rc != 0:
            print("[ERROR] Tests failed; aborting build / 测试未通过，已终止打包。", file=sys.stderr)
            return rc

    # Step 3: Verify PyInstaller and core runtime dependencies
    still_missing = _find_missing_modules(include_pytest=False)
    if still_missing:
        missing_str = ", ".join(still_missing)
        print(
            f"[ERROR] Required modules still missing: {missing_str}\n"
            '        Install them via: pip install -e ".[dev,packaging]"\n'
            f"[错误] 仍缺少必要依赖 ({missing_str})，请先安装或移除 --no-install-deps。",
            file=sys.stderr,
        )
        return 1

    # Step 4: Run PyInstaller with pdf2word.spec
    build_env = os.environ.copy()
    build_env["PDF2WORD_CONSOLE"] = "1" if args.console else "0"
    build_env["PDF2WORD_ONEDIR"] = "0" if args.onefile else "1"

    rc = _run_step(
        [
            sys.executable,
            "-m",
            "PyInstaller",
            "--clean",
            "--noconfirm",
            str(SPEC_FILE),
        ],
        label="Building PDF2Word executable (正在打包 PDF2Word.exe)",
        cwd=PROJECT_ROOT,
        env=build_env,
    )
    if rc != 0:
        print("[ERROR] PyInstaller build failed / PyInstaller 打包失败。", file=sys.stderr)
        return rc

    # Step 5: Report output artifact and file size
    exe_name = "PDF2Word.exe" if sys.platform.startswith("win") else "PDF2Word"
    if args.onefile:
        output_exe = PROJECT_ROOT / "dist" / exe_name
    else:
        output_exe = PROJECT_ROOT / "dist" / "PDF2Word" / exe_name

    print("\n" + "=" * 64)
    if output_exe.is_file():
        size_bytes = output_exe.stat().st_size
        print("  BUILD SUCCEEDED / 打包成功!")
        print(f"  Output Path : {output_exe}")
        print(f"  File Size   : {_format_size(size_bytes)} ({size_bytes:,} bytes)")
        print("  Usage:")
        print(f"    - Double-click {exe_name} to launch the Desktop GUI (with Web UI button)")
        print(f'    - CLI mode: "{output_exe}" input.pdf --remove-watermarks')
    else:
        print(
            f"  [WARNING] Build completed, but expected binary was not found at:\n"
            f"            {output_exe}",
            file=sys.stderr,
        )
        print("=" * 64)
        return 1
    print("=" * 64)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
