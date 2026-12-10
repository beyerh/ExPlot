"""Check GitHub for a newer ExPlot.

A test version (beta, release candidate) is offered newer test versions and final releases; a final
version is offered final releases only (GitHub's "latest release", which never is a pre-release).
ExPlot 0.8 asks for the latest release too, so it is offered 1.0 only once 1.0 is final.
"""

import json
import re
import ssl
import urllib.request

REPO = "beyerh/ExPlot"
API = f"https://api.github.com/repos/{REPO}/releases"
PAGE = f"https://github.com/{REPO}/releases"

_PRE = {"a": 0, "alpha": 0, "b": 1, "beta": 1, "rc": 2, "c": 2}


def parse(v):
    """'v1.0.0-beta.2', '1.0.0b2', 'ExPlot_0.7.8' -> a comparable tuple, or None.

    (major, minor, patch, stage, n): stage 0 alpha, 1 beta, 2 release candidate, 3 final."""
    m = re.search(r"(\d+)\.(\d+)(?:\.(\d+))?(?:[-.]?(alpha|beta|rc|a|b|c)[-.]?(\d*))?", str(v or ""), re.I)
    if not m:
        return None
    stage = _PRE[m.group(4).lower()] if m.group(4) else 3
    return (int(m.group(1)), int(m.group(2)), int(m.group(3) or 0), stage, int(m.group(5) or 0))


def is_test_version(v):
    p = parse(v)
    return bool(p) and p[3] < 3


def show(v):
    """'1.0.0-beta.2' for a version tuple."""
    major, minor, patch, stage, n = v
    base = f"{major}.{minor}.{patch}"
    return base if stage == 3 else f"{base}-{['alpha', 'beta', 'rc'][stage]}.{n}"


def pretty(v):
    """A version as people read it: '1.0.0b1' -> '1.0.0-beta.1'."""
    p = parse(v)
    return show(p) if p else str(v)


def _get(url, timeout):
    from . import __version__
    req = urllib.request.Request(url, headers={"Accept": "application/vnd.github+json",
                                               "User-Agent": f"ExPlot/{__version__}"})
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
    except Exception:
        ctx = ssl.create_default_context()
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        return json.loads(resp.read().decode("utf-8"))


def newest(releases, current):
    """The newest release (dict) above ``current`` that this version should be offered, or None."""
    cur = parse(current)
    if cur is None:
        return None
    best, best_v = None, cur
    for r in releases:
        if r.get("draft"):
            continue
        v = parse(r.get("tag_name"))
        if v is None or (v[3] < 3 and cur[3] == 3) or r.get("prerelease") and cur[3] == 3:
            continue                                  # a final version is not offered test versions
        if v > best_v:
            best, best_v = r, v
    return best


def check(current, timeout=6):
    """(version text, page url) of a newer version, or None. Raises on network errors."""
    if is_test_version(current):
        releases = _get(API + "?per_page=30", timeout)
    else:
        releases = [_get(API + "/latest", timeout)]
    r = newest(releases, current)
    return (show(parse(r["tag_name"])), r.get("html_url") or PAGE) if r else None
