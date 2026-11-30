"""
Auto-increment patch version in APP_VERSION across sheetpic.py, sheetpic_core/version.py,
and pyproject.toml, then commit and create tag.
Usage: python scripts/auto_bump.py
"""
import os
import re
import subprocess
import sys

SOURCE_FILE = "sheetpic.py"
SYNC_VERSION_FILES = [
    "sheetpic.py",
    os.path.join("sheetpic_core", "version.py"),
]
PYPROJECT_FILE = "pyproject.toml"
VERSION_PATTERN = r'(APP_VERSION\s*=\s*")(\d+\.\d+\.\d+)(")'
PYPROJECT_VERSION_PATTERN = r'(^version\s*=\s*")(\d+\.\d+\.\d+)(")'


def get_current_version():
    with open(SOURCE_FILE, "r", encoding="utf-8") as f:
        m = re.search(VERSION_PATTERN, f.read())
    if not m:
        print(f"ERROR: APP_VERSION not found in {SOURCE_FILE}")
        sys.exit(1)
    return m.group(2)


def get_latest_tag_version():
    """Get the highest existing version tag from git."""
    r = subprocess.run(
        ["git", "tag", "--list", "v*.*.*", "--sort=-v:refname"],
        capture_output=True, text=True
    )
    for line in r.stdout.strip().splitlines():
        tag = line.strip()
        ver = tag.lstrip("v")
        parts = ver.split(".")
        if len(parts) == 3 and all(p.isdigit() for p in parts):
            return ver
    return None


def bump_patch(version):
    major, minor, patch = version.split(".")
    return f"{major}.{minor}.{int(patch) + 1}"


def update_files(new_version):
    updated = []
    for path in SYNC_VERSION_FILES:
        if not os.path.exists(path):
            continue
        with open(path, "r", encoding="utf-8") as f:
            content = f.read()
        new_content = re.sub(VERSION_PATTERN, rf'\g<1>{new_version}\3', content)
        if new_content != content:
            with open(path, "w", encoding="utf-8") as f:
                f.write(new_content)
        updated.append(path)

    if os.path.exists(PYPROJECT_FILE):
        with open(PYPROJECT_FILE, "r", encoding="utf-8") as f:
            content = f.read()
        new_content = re.sub(
            PYPROJECT_VERSION_PATTERN,
            rf'\g<1>{new_version}\3',
            content,
            count=1,
            flags=re.MULTILINE,
        )
        if new_content != content:
            with open(PYPROJECT_FILE, "w", encoding="utf-8") as f:
                f.write(new_content)
        updated.append(PYPROJECT_FILE)
    return updated


def git(*args, check=True):
    r = subprocess.run(["git"] + list(args), capture_output=True, text=True)
    if r.returncode != 0:
        if check:
            print(f"git {' '.join(args)} failed: {r.stderr}")
            sys.exit(1)
        return None
    return r.stdout.strip()


def _sync_remote():
    """Fetch + rebase local branch onto its remote tip so subsequent push is
    fast-forward. Also fetch all tags so latest-tag detection is correct."""
    git("fetch", "--prune", "--tags", "--force", "origin", check=False)
    branch = git("rev-parse", "--abbrev-ref", "HEAD", check=False)
    if branch and branch != "HEAD":
        git("pull", "--rebase", "origin", branch, check=False)


def main():
    os.chdir(os.path.join(os.path.dirname(__file__), ".."))

    _sync_remote()

    file_ver = get_current_version()
    tag_ver = get_latest_tag_version()

    if tag_ver and _ver_tuple(tag_ver) >= _ver_tuple(file_ver):
        base = tag_ver
    else:
        base = file_ver

    new = bump_patch(base)
    tag = f"v{new}"

    r = subprocess.run(["git", "rev-parse", tag], capture_output=True)
    if r.returncode == 0:
        print(f"Tag {tag} already exists, skip bump")
        return

    updated_files = update_files(new)
    print(f"Version: {base} -> {new}")

    git("add", *updated_files)
    git("commit", "-m", f"Bump to {tag} [skip ci]")

    branch = git("rev-parse", "--abbrev-ref", "HEAD", check=False) or "main"
    push = subprocess.run(["git", "push", "origin", branch],
                          capture_output=True, text=True)
    if push.returncode != 0:
        print(f"Initial push rejected, rebasing and retrying:\n{push.stderr}")
        git("pull", "--rebase", "origin", branch, check=False)
        git("push", "origin", branch)

    git("tag", tag)
    git("push", "origin", tag)
    print(f"Pushed tag {tag}")


def _ver_tuple(v):
    return tuple(int(x) for x in v.split("."))


if __name__ == "__main__":
    main()
