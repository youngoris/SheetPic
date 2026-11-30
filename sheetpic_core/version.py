"""Application version constants and robust SemVer comparison."""
import re

APP_VERSION = "1.0.46"
GITHUB_URL = "https://github.com/youngoris/SheetPic"

_SEMVER_RE = re.compile(
    r"^[vV]?(?P<major>\d+)(?:\.(?P<minor>\d+))?(?:\.(?P<patch>\d+))?"
    r"(?:[-.]?(?P<pre>a|alpha|b|beta|rc|dev)\.?((?P<pre_num>\d+))?)?"
    r"(?:\+.*)?$"
)
_PRE_ORDER = {
    "dev": 0,
    "a": 1,
    "alpha": 1,
    "b": 2,
    "beta": 2,
    "rc": 3,
    None: 4,
}


def parse_version(version_str):
    """Parse a version string (including prereleases) into a comparable key.

    Returns None if the string is not a valid version.
    """
    if not version_str or not isinstance(version_str, str):
        return None
    cleaned = version_str.strip()
    if not cleaned:
        return None
    try:
        from packaging.version import InvalidVersion, Version

        return Version(cleaned.lstrip("vV"))
    except ImportError:
        pass
    except Exception:
        # packaging rejected it; fall through to regex fallback or return None
        pass

    match = _SEMVER_RE.match(cleaned)
    if not match:
        return None
    major = int(match.group("major"))
    minor = int(match.group("minor") or 0)
    patch = int(match.group("patch") or 0)
    pre = match.group("pre")
    pre_rank = _PRE_ORDER.get(pre.lower() if pre else None, 4)
    pre_num = int(match.group("pre_num") or 0) if pre else 0
    return (major, minor, patch, pre_rank, pre_num)


def is_newer_version(remote_str, local_str):
    """Return True if remote_str is strictly newer than local_str."""
    remote = parse_version(remote_str)
    local = parse_version(local_str)
    if remote is None or local is None:
        return False
    if type(remote) is not type(local):
        # Fallback: compare normalized tuple form
        remote = _parse_tuple_fallback(remote_str)
        local = _parse_tuple_fallback(local_str)
        if remote is None or local is None:
            return False
    return remote > local


def _parse_tuple_fallback(version_str):
    match = _SEMVER_RE.match(str(version_str).strip())
    if not match:
        return None
    pre = match.group("pre")
    return (
        int(match.group("major")),
        int(match.group("minor") or 0),
        int(match.group("patch") or 0),
        _PRE_ORDER.get(pre.lower() if pre else None, 4),
        int(match.group("pre_num") or 0) if pre else 0,
    )
