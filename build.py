"""
SheetPic 统一打包脚本 (本地与 GitHub Actions 共用同一份打包配置)
用法:
  macOS:         python3 build.py           → 产出 dist/SheetPic.dmg
  macOS (CI):    python3 build.py --ci      → 产出 dist/SheetPic-macOS-ARM64.dmg
  Windows:       python build.py            → 产出 dist/SheetPic.exe
  Windows (CI):  python build.py --ci       → 产出 dist/SheetPic-Windows-x64.exe
  Windows ARM64: python build.py arm64      → 产出 dist/SheetPic.exe
  预览命令:       python3 build.py --dry-run
"""
import argparse
import os
import platform
import re
import shutil
import subprocess
import sys

# Ensure UTF-8 console output on Windows CI runners (default cp1252 cannot encode CJK)
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

APP_NAME = "SheetPic"
MAIN_SCRIPT = "sheetpic.py"
DIST_DIR = "dist"
BUILD_DIR = "build"

EXCLUDES = [
    "tqdm",
    "setuptools",
    "unittest",
    "test",
    "distutils",
    "lib2to3",
    "pydoc",
    "tkinter.test",
    "numpy.testing",
    "pytest",
]

HIDDEN_IMPORTS = [
    "xlrd",
    "lxml",
    "lxml.etree",
    "lxml.html",
    "tkinterdnd2",
    "packaging",
    "packaging.version",
]

COLLECT_ALL = [
    "tkinterdnd2",
]

COLLECT_SUBMODULES = [
    "sheetpic_core",
]


def read_app_version(source_file=MAIN_SCRIPT):
    try:
        with open(source_file, "r", encoding="utf-8") as f:
            m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', f.read())
            if m:
                return m.group(1)
    except OSError:
        pass
    return "1.0.0"


def build_pyinstaller_cmd(target_os, python_executable=None, icon_exists=None):
    """Build deterministic PyInstaller command list shared across macOS, Windows, and CI."""
    py = python_executable or sys.executable
    is_darwin = target_os == "Darwin"
    mode_flag = "--onedir" if is_darwin else "--onefile"
    icon_file = "icon.icns" if is_darwin else "icon.ico"
    has_icon = os.path.exists(icon_file) if icon_exists is None else bool(icon_exists)

    cmd = [
        py,
        "-m",
        "PyInstaller",
        "--windowed",
        mode_flag,
        "--noconfirm",
        "--clean",
        f"--name={APP_NAME}",
    ]
    if has_icon:
        cmd.append(f"--icon={icon_file}")
        if not is_darwin:
            cmd.extend(["--add-data", f"{icon_file};."])

    for mod in EXCLUDES:
        cmd.extend(["--exclude-module", mod])
    for mod in HIDDEN_IMPORTS:
        cmd.extend(["--hidden-import", mod])
    for pkg in COLLECT_ALL:
        cmd.extend(["--collect-all", pkg])
    for pkg in COLLECT_SUBMODULES:
        cmd.extend(["--collect-submodules", pkg])

    cmd.append(MAIN_SCRIPT)
    return cmd


def run(cmd, check=True, dry_run=False):
    printable = " ".join(cmd) if isinstance(cmd, list) else cmd
    print(f"  > {printable}")
    if dry_run:
        return subprocess.CompletedProcess(cmd, 0, "", "")
    result = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if result.returncode != 0 and check:
        print(f"  ERROR: {result.stderr}")
        if result.stdout:
            print(f"  STDOUT: {result.stdout}")
        sys.exit(1)
    return result


def _clean_dirs(dry_run=False):
    if dry_run:
        return
    for d in [DIST_DIR, BUILD_DIR]:
        if os.path.exists(d):
            shutil.rmtree(d)


def build_macos(ci=False, dry_run=False):
    """macOS: PyInstaller → Info.plist 版本号 → ad-hoc 签名 → DMG"""
    app_path = os.path.join(DIST_DIR, f"{APP_NAME}.app")
    dmg_name = f"{APP_NAME}-macOS-ARM64.dmg" if ci else f"{APP_NAME}.dmg"
    dmg_path = os.path.join(DIST_DIR, dmg_name)

    _clean_dirs(dry_run=dry_run)

    print("=" * 50)
    print("步骤 1: PyInstaller 打包")
    print("=" * 50)
    run(build_pyinstaller_cmd("Darwin"), dry_run=dry_run)

    version = read_app_version()
    plist_path = os.path.join(app_path, "Contents", "Info.plist")
    if not dry_run and os.path.exists(plist_path):
        with open(plist_path, "r", encoding="utf-8") as f:
            plist = f.read()
        plist = plist.replace("<string>0.0.0</string>", f"<string>{version}</string>", 1)
        if "CFBundleShortVersionString" not in plist:
            plist = plist.replace(
                "</dict>\n</plist>",
                f"\t<key>CFBundleShortVersionString</key>\n\t<string>{version}</string>\n</dict>\n</plist>",
            )
        with open(plist_path, "w", encoding="utf-8") as f:
            f.write(plist)
        print(f"  版本号: {version}")

    print()
    print("=" * 50)
    print("步骤 2: ad-hoc 签名")
    print("=" * 50)
    if dry_run or os.path.exists(app_path):
        run(["codesign", "--force", "--deep", "--sign", "-", app_path], dry_run=dry_run)
        result = run(["codesign", "--verify", "--deep", "--strict", app_path], check=False, dry_run=dry_run)
        print(f"  签名{'成功' if result.returncode == 0 else '验证失败'} ✓")
    else:
        print(f"  ERROR: 未找到 {app_path}")
        sys.exit(1)

    print()
    print("=" * 50)
    print("步骤 3: 创建 DMG")
    print("=" * 50)
    _create_dmg(app_path, dmg_path, dry_run=dry_run)

    print()
    print("=" * 50)
    print("打包完成")
    print("=" * 50)
    if not dry_run and os.path.exists(dmg_path):
        size = os.path.getsize(dmg_path) / 1024 / 1024
        print(f"  输出: {dmg_path} ({size:.1f} MB)")
        print("  用法: 双击 DMG → 拖动 SheetPic 到 Applications 文件夹")


def _create_dmg(app_path, dmg_path, dry_run=False):
    """用 hdiutil 创建 DMG（包含 Applications 快捷方式）"""
    dmg_staging = os.path.join(DIST_DIR, "dmg_staging")
    if not dry_run:
        if os.path.exists(dmg_staging):
            shutil.rmtree(dmg_staging)
        os.makedirs(dmg_staging)
        shutil.copytree(app_path, os.path.join(dmg_staging, f"{APP_NAME}.app"), symlinks=True)
        os.symlink("/Applications", os.path.join(dmg_staging, "Applications"))
        if os.path.exists(dmg_path):
            os.remove(dmg_path)

    run(
        [
            "hdiutil",
            "create",
            "-volname",
            APP_NAME,
            "-srcfolder",
            dmg_staging,
            "-ov",
            "-format",
            "UDZO",
            dmg_path,
        ],
        dry_run=dry_run,
    )

    if not dry_run:
        shutil.rmtree(dmg_staging)
    print("  DMG 创建成功 ✓")


def build_windows(arch="x86_64", ci=False, dry_run=False):
    """Windows: PyInstaller → 单 exe"""
    arch_label = "ARM64" if arch.lower() == "arm64" else "x86_64"
    print(f"平台: Windows ({arch_label})")
    print(f"Python: {sys.version.split()[0]}")
    print(f"打包: {MAIN_SCRIPT} → {APP_NAME}")
    print()

    _clean_dirs(dry_run=dry_run)

    print("=" * 50)
    print("步骤 1: PyInstaller 打包")
    print("=" * 50)
    run(build_pyinstaller_cmd("Windows"), dry_run=dry_run)

    exe_path = os.path.join(DIST_DIR, f"{APP_NAME}.exe")
    if ci:
        suffix = "ARM64" if arch_label == "ARM64" else "x64"
        ci_exe_path = os.path.join(DIST_DIR, f"{APP_NAME}-Windows-{suffix}.exe")
        if not dry_run and os.path.exists(exe_path):
            os.replace(exe_path, ci_exe_path)
            exe_path = ci_exe_path
        elif dry_run:
            exe_path = ci_exe_path

    print()
    print("=" * 50)
    print("打包完成")
    print("=" * 50)
    if not dry_run and os.path.exists(exe_path):
        size = os.path.getsize(exe_path) / 1024 / 1024
        print(f"  输出: {exe_path} ({size:.1f} MB)")
        print(f"  架构: {arch_label}")
        print("  签名: 无（SmartScreen 会弹警告，点仍要运行即可）")


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="SheetPic unified build script")
    parser.add_argument("arch", nargs="?", default="x86_64", help="Target arch label (e.g. arm64)")
    parser.add_argument("--ci", action="store_true", help="Output CI release artifact filenames")
    parser.add_argument("--dry-run", action="store_true", help="Print build commands without executing")
    return parser.parse_args(argv)


def build(argv=None):
    args = parse_args(argv)
    system = platform.system()
    print(f"平台: {system}")
    print(f"Python: {sys.version.split()[0]}")
    print(f"打包: {MAIN_SCRIPT} → {APP_NAME}")
    print()

    if system == "Darwin":
        build_macos(ci=args.ci, dry_run=args.dry_run)
    elif system == "Windows":
        build_windows(arch=args.arch, ci=args.ci, dry_run=args.dry_run)
    else:
        print(f"不支持的平台: {system}")
        sys.exit(1)


if __name__ == "__main__":
    build()
