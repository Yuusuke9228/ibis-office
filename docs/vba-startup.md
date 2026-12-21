# Measuring native startup with and without a separate VBA library

The optional build configuration below gives LLVM a single code generation
unit per crate for ibis-vba and ibis-office-xlsx. It keeps the release
optimization level. It can increase compile time and peak compiler memory,
so we leave the default profile alone. Revisit the crate list when VBA moves
to a library in the upstream tree.

## Reproduction

Run from the root of each revision, substituting a separate output path per
build. Use the same toolchain, target, distribution environment, signing
policy and app data. Omit the --config argument on the baseline.

```sh
. scripts/dist-profile.sh
cargo --config scripts/vba-compact.toml build --locked --release -p ibis-office-app --bin ibisOffice
```

Keep any DLLs next to the correct executable in separate directories. Launch
in a graphical session with no other ibisOffice instance or build running.
Only use disposable workbooks from a trusted source. The normal add-in and
macro policies of the application still apply.

```sh
python3 scripts/compare-vba-startup.py before/ibisOffice after/ibisOffice --pairs 10
python3 scripts/compare-vba-startup.py before/ibisOffice after/ibisOffice --pairs 10 --document crates/ibis-office-xlsx/src/fixtures/row-fit-shared-border.xlsx
```

Use --before-lib and --after-lib once per associated library to count the
combined bytes. These are explicit inputs. The script does not discover or
load DLLs. It requires --timing output on stderr from both executables.
For Windows comparisons, apply the same process creation time measurement to
both builds to include loader work. Older Windows builds start timing later.

For a cold-start trial, use a single executable argument after reboot. Collect
independent trials for each revision, alternating which build is tested on
successive boots. Keep the first launch separate from repeated launches.
Compare first-frame, document-frame and the first actual macro invocation
separately. Also check that a plain workbook does not load the VBA library
unless an installed add-in requires it. Verify this with a module-load trace
on the DLL build. A short vba-duration alone cannot prove it.

## macOS measurement on the integrated 0.8.13 branch

Apple M4 Pro, macOS 27.3, rustc 1.95.0, stripped arm64 release executables.
Baseline 926543f4, candidate d2c9aa59 with scripts/vba-compact.toml. Both
builds link VBA into the application. This compares the combined change,
including storage and startup code. It does not isolate compiler effects.

| Metric | Baseline | Candidate |
| --- | ---: | ---: |
| Executable bytes | 176,974,096 | 173,404,480 |
| Inline bytes in ibis_office_xlsx::State | 68,224 | 50,256 |
| First observed launch to first frame, ms | 2,132.2 | 1,980.5 |
| Repeated blank first frame, median ms | 336.3 | 334.25 |
| Repeated XLSX document frame, median ms | 468.15 | 466.1 |

Each case used one initial pair followed by ten pairs in alternating order.
The first blank launch included 1,794.4 and 1,638.9 ms respectively before
the main marker. No reboot or cache flush was performed. The single first
pair cannot establish a cold-start improvement. Repeated blank first-frame
ranges overlapped (324.7–346.4 and 331.4–344.4 ms), as did document-frame
ranges (450.4–476.3 and 455.8–475.7 ms). The workbook preparation markers
spanned 0.0–0.1 ms at 0.1 ms resolution for this XLSX. The state sizes are
Rust size_of values, excluding heap allocations and unrelated process memory.
These measurements do not cover Windows execution, the upstream DLL, or
first macro latency.
