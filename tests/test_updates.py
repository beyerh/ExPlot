"""The update check (explot/updates.py): which releases are offered to which version. No network."""

import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.updates import is_test_version, newest, parse, show  # noqa: E402


def rel(tag, pre=False, draft=False):
    return {"tag_name": tag, "prerelease": pre, "draft": draft, "html_url": f"https://x/{tag}"}


def test_parse_both_spellings():
    assert parse("v1.0.0-beta.2") == parse("1.0.0b2") == (1, 0, 0, 1, 2)
    assert parse("v1.0.0") > parse("v1.0.0-rc.1") > parse("v1.0.0-beta.9") > parse("1.0.0b1") > parse("v0.8.2")
    assert parse("ExPlot_0.7.8") == (0, 7, 8, 3, 0) and parse("nonsense") is None
    assert show(parse("1.0.0b3")) == "1.0.0-beta.3" and show(parse("v1.0.0")) == "1.0.0"
    assert is_test_version("1.0.0b1") and not is_test_version("1.0.0")


def test_test_versions_get_newer_tests_and_finals():
    releases = [rel("v1.0.0-beta.2", True), rel("v1.0.0-beta.1", True), rel("v0.8.2"), rel("v1.0.0-beta.3", True, True)]
    assert newest(releases, "1.0.0b1")["tag_name"] == "v1.0.0-beta.2"       # drafts are skipped
    assert newest(releases, "1.0.0b2") is None
    assert newest(releases + [rel("v1.0.0")], "1.0.0b2")["tag_name"] == "v1.0.0"


def test_final_versions_get_finals_only():
    releases = [rel("v1.1.0-beta.1", True), rel("v1.0.1")]
    assert newest(releases, "1.0.0")["tag_name"] == "v1.0.1"
    assert newest([rel("v1.1.0-beta.1", True)], "1.0.0") is None


if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
        except Exception as e:
            failed += 1
            import traceback
            traceback.print_exc()
            print("FAIL", t.__name__, e)
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
