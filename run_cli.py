"""Command-line version (for admins / testing):
    python run_cli.py <folder or files...>              trial balance
    python run_cli.py --daybook <folder or files...>    day book export only"""
import sys
import time
from pathlib import Path

from tally_engine import Runner

APP_DIR = Path(__file__).parent


def expand(args):
    out = []
    for a in args:
        p = Path(a)
        out += sorted(p.glob("*.txt")) if p.is_dir() else [p]
    return out


if __name__ == "__main__":
    args = sys.argv[1:]
    mode = "daybook" if "--daybook" in args else "tb"
    files = expand([a for a in args if a != "--daybook"])
    last = [0.0]

    def progress(f, msg):
        if time.time() - last[0] > 5 or f >= 1:
            print(f"{f:6.1%}  {msg}", flush=True)
            last[0] = time.time()

    res = Runner(files, APP_DIR / "subsidiaries.yaml", progress, mode=mode).run()
    print(f"\nRESULT: {res.status}   {res.company}  {res.period_from} to {res.period_to}  ({res.seconds:.0f}s)")
    for c in res.checks:
        print(f"[{c.status}] {c.title}\n    " + c.detail.replace("\n", "\n    "))
    print("\nExcel:", res.excel)
    print(res.summary)
    sys.exit(0 if res.status != "FAIL" else 1)
