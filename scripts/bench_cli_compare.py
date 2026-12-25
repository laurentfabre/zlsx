"""Compare installed and candidate zlsx on bundled corpus paths (macOS/Linux)."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import statistics
import subprocess
import sys
import tempfile
import time

CASES = ("frictionless_2sheets", "openxlsx_loadExample", "ecdc_covid", "wdi_excel")


def measure(exe, fixture, output):
    start = time.perf_counter_ns()
    with subprocess.Popen([exe, "rows", fixture], stdout=output) as child:
        _, status, usage = os.wait4(child.pid, 0)
        child.returncode = os.waitstatus_to_exitcode(status)
        if child.returncode:
            raise subprocess.CalledProcessError(child.returncode, child.args)
    elapsed = (time.perf_counter_ns() - start) / 1e6
    return elapsed, usage.ru_maxrss / (1048576 if sys.platform == "darwin" else 1024)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("binaries", nargs="+", type=Path)
    parser.add_argument("--runs", default=3, type=int)
    args = parser.parse_args()
    if args.runs < 1:
        parser.error("--runs must be positive")
    binaries = [p.resolve(strict=True) for p in args.binaries]
    if len(set(binaries)) != len(binaries):
        parser.error("two inputs resolve to the same executable")
    for case in CASES:
        fixture = Path(__file__).resolve().parents[1] / "tests/corpus" / (case + ".xlsx")
        digest = None
        timings = {exe: [] for exe in binaries}
        for exe in binaries:
            with tempfile.TemporaryFile() as output:
                measure(exe, fixture, output)
                output.seek(0)
                h = hashlib.sha256()
                rows = 0
                for line in output:
                    if b'"kind":"error"' in line:
                        raise ValueError(f"{exe}: inline error in {case}")
                    h.update(line)
                    rows += 1
                if not rows or (digest and h.hexdigest() != digest):
                    raise ValueError(f"{exe}: empty or divergent stream for {case}")
                digest = h.hexdigest()
        # Rotate the first binary to reduce fixed-order effects.
        for i in range(args.runs):
            offset = i % len(binaries)
            for exe in binaries[offset:] + binaries[:offset]:
                timings[exe].append(measure(exe, fixture, subprocess.DEVNULL))
        for exe, samples in timings.items():
            ms, rss = (statistics.median(column) for column in zip(*samples))
            print(json.dumps(dict(binary=exe.name, case=case, rows=rows, sha256=digest,
                                  runs=args.runs, median_ms=round(ms, 2),
                                  median_peak_mib=round(rss, 2), index=binaries.index(exe))), flush=True)


if __name__ == "__main__":
    main()
