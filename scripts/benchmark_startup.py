"""Measure fresh-process imports only; never opens Excel or contacts a server."""
from __future__ import annotations

import json
from pathlib import Path
import statistics
import subprocess
import sys


def main():
    root = Path(__file__).resolve().parents[1]
    code = """
import json, sys, time
started = time.perf_counter()
import modern_shell
print(json.dumps({
    "seconds": time.perf_counter() - started,
    "heavy_modules": [name for name in
        ("pandas", "numpy", "openpyxl", "xlwings", "pypdf", "tkinter")
        if name in sys.modules],
}))
"""
    samples = [json.loads(subprocess.check_output(
        [sys.executable, "-c", code], cwd=root, text=True, timeout=60,
    )) for _ in range(5)]
    print(json.dumps({
        "scope": "Fresh Python processes with warm OS file cache; imports only, not full launch",
        "samples_seconds": [round(item["seconds"], 3) for item in samples],
        "median_seconds": round(statistics.median(item["seconds"] for item in samples), 3),
        "heavy_modules": samples[-1]["heavy_modules"],
    }, indent=2))


if __name__ == "__main__":
    main()
