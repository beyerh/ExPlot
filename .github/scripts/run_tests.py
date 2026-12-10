"""Run every tests/test_*.py; print the output, and for a failing file a GitHub error annotation with
its last lines (annotations can be read on the run page and through the API without logging in)."""
import glob
import os
import subprocess
import sys

status = 0
for t in sorted(glob.glob("tests/test_*.py")):
    print(f"::group::{t}", flush=True)
    p = subprocess.run([sys.executable, t], capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = p.stdout + p.stderr
    print(out, flush=True)
    print("::endgroup::", flush=True)
    if p.returncode:
        status = 1
        lines = [ln for ln in out.splitlines() if "qt.qpa" not in ln and "propagateSize" not in ln]
        msg = "\n".join(lines[-60:]).replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")
        print(f"::error title={os.path.basename(t)} failed::{msg}", flush=True)
sys.exit(status)
