#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-only
"""Compare two native ibisOffice builds. Use only disposable, trusted test inputs.

Each executable must support --timing and --quit-after-first-frame. First
launch is reported separately and does not imply an empty OS page cache.
Supply all VBA shared libraries for each build to compare their total sizes.
To sample a single launch after a reboot, supply just one executable.
"""
import argparse
import json
from pathlib import Path
import re
import statistics
import subprocess
import time


def parse_stages(log, document):
    stages = {}
    for key, value in re.findall(
        rb"ibisOffice timing: ([a-z-]+) ([0-9]+(?:\.[0-9]+)?)\r?$", log, re.M
    ):
        stages.setdefault(key.decode("ascii"), float(value))
    required = ["first-frame", "second-frame"]
    if document:
        required.extend(["loaded", "document-frame", "document-second-frame"])
    for stage in required:
        if stage not in stages:
            raise ValueError(f"Missing {stage} in --timing output")
    if "vba-start" in stages or "vba-ready" in stages:
        if not {"vba-start", "vba-ready"} <= stages.keys():
            raise ValueError("Incomplete VBA startup timing")
        stages["vba-duration"] = round(stages["vba-ready"] - stages["vba-start"], 2)
    return stages


def launch(binary, document):
    cmd = [str(binary), "--timing", "--quit-after-first-frame"]
    if document:
        cmd.append(str(document))
    start = time.perf_counter()
    result = subprocess.run(cmd, capture_output=True, timeout=120, check=True)
    elapsed = (time.perf_counter() - start) * 1000
    stages = parse_stages(result.stderr, document)
    stages["process-to-exit"] = round(elapsed, 2)
    return stages


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("before", "after"):
        parser.add_argument(name, type=Path, nargs="?" if name == "after" else None)
        parser.add_argument(f"--{name}-lib", action="append", type=Path, default=[])
    parser.add_argument("--document", type=Path)
    parser.add_argument("--pairs", type=int, default=10, help="Repeated pairs after first launch")
    args = parser.parse_args()
    if args.pairs < 1:
        parser.error("At least one repeated pair is required")
    if args.after is None and args.after_lib:
        parser.error("--after-lib requires a second executable")
    names = ("before", "after") if args.after else ("before",)
    binaries = {}
    report = {}
    for name in names:
        exe = getattr(args, name).resolve(strict=True)
        files = [exe, *(p.resolve(strict=True) for p in getattr(args, name + "_lib"))]
        if len(set(files)) != len(files) or not all(p.is_file() for p in files):
            parser.error(f"Expected distinct regular files for {name}")
        binaries[name] = exe
        report[name] = dict(executable_bytes=exe.stat().st_size,
                            combined_bytes=sum(p.stat().st_size for p in files), runs=[])
    document = args.document.resolve(strict=True) if args.document else None
    if document and not document.is_file():
        parser.error("Expected a document file")
    for i in range(args.pairs + 1 if args.after else 1):
        for name in names if i % 2 == 0 else reversed(names):
            run = launch(binaries[name], document)
            if i == 0:
                report[name]["first_ms"] = run
            else:
                report[name]["runs"].append(run)
    for data in report.values():
        runs = data["runs"]
        if not runs:
            continue
        data["median_ms"] = {
            key: round(statistics.median(r[key] for r in runs), 2)
            for key in runs[0] if all(key in r for r in runs)
        }
    print(json.dumps(report, indent=2))


if __name__ == "__main__":
    main()
