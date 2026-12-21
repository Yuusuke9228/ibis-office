# SPDX-License-Identifier: AGPL-3.0-only
"""Run the six source checks against an ibisOffice distribution checkout."""

import argparse
import os
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
INPUTS = [
    "ios/Info.plist",
    "ios/main.m",
    "android/AndroidManifest.xml",
    "android/src/jp/ne/ibis/ibisOffice/IbisActivity.java",
    *(f"{system}/quicklook/{plist}"
      for system in ("ios", "macos")
      for plist in ("Info.plist", "Info-thumbnail.plist")),
]
TESTS = {
    "ibis-formats": [
        "document_types::tests::dt5_the_ios_plist_is_the_generated_one",
        "document_types::tests::dt7_the_quick_look_types_are_declared",
        "document_types::tests::dt9_android_manifest_matches_the_open_and_send_lists",
    ],
    "ibis-office-shell": [
        "k0111_default_app_tests::k0111_android_package_constant_matches_the_manifest",
        "recent_files::tests::p07_the_copy_is_temporary_and_made_from_the_original_at_each_open",
        "recent_files::tests::p08_p09_the_originals_are_kept_across_restarts",
    ],
}


def results(names, output):
    lines = set(output.splitlines())
    for name in names:
        if f"test {name} ... ok" in lines:
            yield name, "ok"
        elif f"test {name} ... FAILED" in lines:
            yield name, "FAILED"
        else:
            yield name, "NOT RUN"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--apps", type=Path, default=os.environ.get("IBIS_APPS_DIR", ROOT / "apps"))
    parser.add_argument("--summary", action="store_true",
                        help="Print only public test names and statuses, omitting local paths and assertion output")
    opts = parser.parse_args()
    apps = opts.apps.resolve()
    if (ROOT / "apps").exists() and apps != (ROOT / "apps").resolve():
        parser.error("The checkout already contains apps. Use its own source.")
    missing = [item for item in INPUTS if not (apps / item).is_file()]
    if missing:
        if opts.summary:
            print(f"BLOCKED: {len(missing)} required files missing. No tests ran.")
        else:
            print("Distribution checks blocked. Missing under", apps, file=sys.stderr)
            for item in missing:
                print(item, file=sys.stderr)
        return 2

    env = dict(os.environ, IBIS_APPS_DIR=str(apps), CARGO_TERM_COLOR="never")
    failed = False
    for crate, names in TESTS.items():
        run = subprocess.run(
            ["cargo", "test", "--locked", "-p", crate, "--lib", "--", "--exact", *names],
            cwd=ROOT, env=env, stdout=subprocess.PIPE, text=True, errors="replace",
            stderr=subprocess.PIPE if opts.summary else None,
        )
        checks = list(results(names, run.stdout))
        if opts.summary:
            for name, status in checks:
                print(f"{crate} {name} {status}")
            print(f"{crate} exit {run.returncode}")
        else:
            print(run.stdout, end="")
        if run.returncode or any(status != "ok" for _, status in checks):
            failed = True
    return int(failed)


if __name__ == "__main__":
    sys.exit(main())
