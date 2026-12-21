#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-only
"""Run the XLSX library tests against saved Excel results. Never launch Excel."""

import argparse
import os
from pathlib import Path
import subprocess
import sys


ROOT = Path(__file__).resolve().parents[1]


def fixtures(root, windows, *, target_platform=sys.platform):
    geometry = root / "geometry"
    forms = root / "forms4"
    short, long = ("Win", "Windows") if windows else ("Mac", "Mac")
    earlier = root.parent / "vba-five-1128"
    manual = root.parent / "vba-parity-manual-1128"
    matrix = root.parent / "vba-auto-matrix-1128"
    integrated = manual / "WindowsIntegrated"
    paths = {
        "CONTROL_FLOW_EXCEL_RESULT": matrix / "NestedControlFlow",
        "NEGATIVE_DATE_EXCEL_RESULT": matrix / "NegativeDates",
        "FORMAT_OPTIONAL_EXCEL_RESULT": matrix / "OptionalPicturesV2",
        "SORT_COLUMNS_EXCEL_RESULT": matrix / "SortColumnsV3",
        "CLEAR_COMMENTS_EXCEL_RESULT": matrix / "ClearComments",
        "GEOMETRY_TYPES_EXCEL_RESULT": geometry / f"Geometry{short}",
        "ACTIVE_TYPES_EXCEL_RESULT": geometry / f"IndexedTypes{long}",
        "VALIDATION_AREAS_EXCEL_RESULT": geometry / f"ValidationAreas{long}",
        "VALIDATION_ANCHOR_EXCEL_RESULT": geometry / f"AnchorBands{short}",
        "RELATIVE_AXES_EXCEL_RESULT": geometry / f"AxisErrors{short}",
        "FONT_INDEX_EXCEL_RESULT": geometry / f"FontIndex2{short}",
        "FILL_INDEX_EXCEL_RESULT": geometry / f"FillRGB{short}",
        "TAB_PALETTE_EXCEL_RESULT": geometry / f"Tab256{short}",
        "PALETTE_DISTANCE_EXCEL_RESULT": geometry / f"Palette512{short}",
        "WITH_IMPORTED_EXCEL_RESULT": geometry / f"ClassImport{long}",
        "FIND_SCOPE_EXCEL_RESULT": geometry / f"LookIn2{short}",
        "LONG_SCIENTIFIC_EXCEL_RESULT": geometry / f"SciWidthBounds{short}",
        "PASTE_LINK_EXCEL_RESULT": geometry / f"LinkShape{short}",
        "FORM_WMF_EXCEL_RESULT": geometry / f"UserFormWmf{short}",
        "ACTIVATE_ORDER_EXCEL_RESULT": geometry / f"Activation{short}",
        "CODENAME_TYPES_EXCEL_RESULT": geometry / f"CodeNameTypes{short}",
        "CROSS_RELEASE_EXCEL_RESULT": geometry / f"Reacquire{short}",
        "RELEASE_LAYOUT_EXCEL_RESULT": geometry / f"LocalScope{short}",
        "CF_ANCHOR_EXCEL_RESULT": geometry / f"ConditionalModes{short}",
        "INTEGRATED_CELL_EXCEL_RESULT": matrix / "CellParity",
        "INTEGRATED_LANGUAGE_EXCEL_RESULT": matrix / "ExcelLanguageParity",
        "INTEGRATED_EXCEL_RESULT": integrated,
        "WINDOWS_INTEGRATED_EXCEL_RESULT": integrated,
        "COLD_AUTO_MACRO_EXCEL_RESULT": matrix / "ColdAutoMacros",
        "AUTO_MACRO_SIGNATURE_EXCEL_RESULT": matrix / "AutoMacroSignatures",
        "WORKSHEET_DATES_EXCEL_RESULT": earlier / ("windows/WorksheetDatesWindows" if windows else "mac/WorksheetDatesMac"),
        "JAPANESE_ERRORS_EXCEL_RESULT": root / "errors/JapaneseErrors",
        "BLANK_FORM_SHOW_EXCEL_RESULT": earlier / f"form-grafts/BlankDirect{long}",
        "MULTIPAGE_FORM_EXCEL_RESULT": earlier / f"form-grafts/MultiPageV9Show{long}",
        "MULTIPAGE_DESIGNER_EDIT_RESULT": root / "vbe-edit2/DesignerEditTarget",
        "SORT_EVENTS_EXCEL_RESULT": geometry / "SortEvents",
        "FIND_OVERLAP_EXCEL_RESULT": geometry / f"Overlap{short}",
        "FIND_REPLACE_OPTIONS_EXCEL_RESULT": manual / "WindowsFindReplace",
        "DEFAULT_SHIFT_EXCEL_RESULT": earlier / "DefaultRangeShift",
        "CLEAR_OUTLINE_EXCEL_RESULT": earlier / "ClearOutlineDisjointMac",
        "PROJECT_CONSTANTS_EXCEL_RESULT": root / f"ProjectConstants{long}",
        "ROUND_EXCEL_RESULT": root / "RoundWindows",
        "NUMERIC_HOLD_EXCEL_RESULT": geometry / "HoldOrderWindows",
        "PICTURE_ASSIGN_EXCEL_RESULT": geometry / f"PictureAssign{short}",
        "STDPICTURE_EXCEL_RESULT": geometry / f"StdPicture{short}",
        "PICTURE_SIZES_WINDOWS_RESULT": geometry / "LoadPicture/PictureDimensionsWin",
        "LOADPICTURE_WINDOWS_RESULT": geometry / "LoadPicture/LoadPictureEmptyWin",
        "FORM_FIXTURE": forms / "ExcelBasicForm",
        "INSPECT_FIXTURE": forms / "ExcelBasicForm",
        "FRAME_NATIVE_FIXTURE": forms / "ExcelDesignerFixture",
        "CHOICE_FORM_FIXTURE": forms / "ExcelDesignerFixture",
        "MULTIPAGE_NATIVE_FIXTURE": forms / "ExcelDesignerFixture",
        "WINDOWS_RESAVE": forms / "DesignRoundTrip",
        "FORM_TEXT_COERCION_RESULT": geometry / f"FormText{short}",
        "CLOSE_LIFETIME_EXCEL_RESULT": geometry / "CloseDispatchWin/CloseDriver",
        "CLOSE_CANCEL_EXCEL_RESULT": geometry / "CloseCancelWin/CloseDriver",
        "EXTERNAL_ADDRESS_EXCEL_RESULT": root / "range2/isolated/Sheet's Address",
        "DEDUP_EVENTS_EXCEL_RESULT": geometry / f"DedupTarget{short}",
        "OFFICE_ENUM_EXCEL_RESULT": geometry / f"OfficeEnums{short}",
        "CURRENT_REGION_EXCEL_RESULT": root / "range/RegionNativeWin",
        "RANGE_END_EXCEL_RESULT": root / "range/RangeEndNativeWin",
        "TYPE_OF_EXCEL_RESULT": root / "range/TypeOfNativeWin",
        "SPECIAL_CELLS_EXCEL_RESULT": root / "range2/isolated/SpecialCellsWindows",
        "MULTI_AREA_ARRAY_EXCEL_RESULT": root / "range2/isolated/ArrayAreasWindows",
        "FIND_AREAS_EXCEL_RESULT": root / "range2/isolated/FindAreasWindows",
        "GENERAL_NUMBER_WIN_RESULT": root / "range/GeneralNumberNativeWin",
        "GENERAL_NUMBER_MAC_RESULT": matrix / "GeneralNumberV2",
        "GENERAL_EXPONENT_WIN_RESULT": root / "range/ExponentEdgesWindows",
        "HIDDEN_TEXT_EXCEL_RESULT": geometry / f"HiddenGeneral{short}",
        "FORMAT_DATE_STYLES_WIN_RESULT": geometry / "CloseDateStylesWin",
        "FORMAT_DATE_STYLES_MAC_RESULT": matrix / "DateStylesV2",
        "TEXT_CASE_WIN_RESULT": geometry / "MaskCaseWin",
        "TEXT_CASE_MAC_RESULT": geometry / "MaskCaseMac",
        "HIJRI_NAMED_WIN_RESULT": geometry / "HijriNamedWin",
        "HIJRI_NAMED_MAC_RESULT": geometry / "HijriNamedMac",
        "COM_OBJECT_ARRAY_EXCEL_RESULT": geometry / "TypedObjects",
        "COM_REFERENCE_EXCEL_RESULT": geometry / "PutRefExcel",
        "REGEXP_ORACLE_EXCEL_RESULT": geometry / "RegularExpressionsWin",
        "REGEXP_TYPED_ORACLE": geometry / "TypedRegExpWin",
        "HIJRI_CALENDAR_EXCEL_RESULT": root / f"HijriDays{long}",
        "TEXT_MASKS_EXCEL_RESULT": geometry / f"TextMasks2{short}",
        "SCIENTIFIC_GROUPS_EXCEL_RESULT": geometry / f"Grouped{short}",
        "PICTURE_SEPARATORS_EXCEL_RESULT": geometry / f"Separator{long}",
        "LITERAL_PICTURES_EXCEL_RESULT": geometry / ("PictureExponent" if windows else "PictureExponentMac"),
        "NUMERIC_PRECISION_EXCEL_RESULT": geometry / f"NumericPrecision{short}",
        "FORMAT_LENGTH_EXCEL_RESULT": geometry / f"LongMasks2{short}",
        "NAMED_COMPOUND_EXCEL_RESULT": geometry / f"CompoundNames2{short}",
    }
    # Font fitting uses Core Text on macOS and GDI on Windows. The two
    # captures differ at four cells. Exercise the native renderer against
    # its own Excel baseline, regardless of the other fixture switches.
    # CellParity includes Medium Date. Generate the Windows counterpart
    # with IBIS_VBA_INTEGRATED_CELL_PROBE_PATH and save it in Windows Excel.
    if target_platform == "win32":
        paths["INTEGRATED_CELL_EXCEL_RESULT"] = matrix / "CellParityWindows"
        paths["FONT_WIDTH_EXCEL_RESULT"] = geometry / "FontWidthWin"
    elif target_platform == "darwin":
        paths["FONT_WIDTH_EXCEL_RESULT"] = geometry / "FontWidthMac"
    # The Windows scalar capture stops on index zero. Its separate nonzero
    # probe has 16 results, while the Mac probe covers all 24 conversions.
    if windows:
        paths["DEDUP_NONZERO_EXCEL_RESULT"] = geometry / "DedupNonZeroWin"
    else:
        paths["DEDUP_COLUMNS_EXCEL_RESULT"] = geometry / "DedupKeys2Mac"
    return {"IBIS_VBA_" + key: path.with_suffix(".xlsm") for key, path in paths.items()}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", nargs="?", type=Path, default=ROOT / "target/vba-gates-14")
    parser.add_argument("--test-binary", type=Path, help="Reuse a locally built XLSX lib test executable")
    parser.add_argument(
        "--ignored-only", action="store_true",
        help="Run only the opt-in comparisons, independently of the normal library tests",
    )
    parser.add_argument(
        "--named-controls-windows", type=Path,
        help="Compare the saved Windows Excel type names for new standard controls",
    )
    parser.add_argument("--sort-moved", type=Path, help="Workbook saved by Excel after CheckMovedFormula")
    parser.add_argument("--date-captures", type=Path, help="Directory containing Clock3 and Japan workbooks saved by Excel")
    parser.add_argument(
        "--automation-captures", type=Path,
        help="Require saved Excel dictionary, RefEdit, Characters, matrix and OpenText results",
    )
    parser.add_argument(
        "--modal-new", type=Path,
        help="Compare a workbook saved in Excel after running ProbeNewForm",
    )
    parser.add_argument(
        "--modal-new-mac", type=Path,
        help="Use a separate Mac Excel ProbeNewForm capture for the Mac profile",
    )
    parser.add_argument(
        "--modeless", nargs=2, type=Path, metavar=("MAC", "WINDOWS"),
        help="Compare both saved ProbeModeless workbooks with the runtime lifecycle trace",
    )
    parser.add_argument(
        "--modeless-focus-windows", type=Path,
        help="Compare the separate Windows Excel ProbeModeless capture with DoEvents",
    )
    parser.add_argument(
        "--axis-windows", type=Path,
        help="Compare saved ProbeAxes results from Windows Excel",
    )
    parser.add_argument(
        "--background-windows", type=Path,
        help="Compare the Windows ProbeNewForm picture and tile trace",
    )
    args = parser.parse_args()
    if args.modal_new_mac and not args.modal_new:
        parser.error("--modal-new-mac requires --modal-new for the Windows profile")
    root = args.directory.resolve()
    profiles = [fixtures(root, windows) for windows in (False, True)]
    if args.named_controls_windows:
        profiles[1]["IBIS_VBA_NAMED_FORM_TYPE_EXCEL_RESULT"] = args.named_controls_windows.resolve()
    if args.axis_windows:
        profiles[1]["IBIS_VBA_AXIS_RESULT"] = args.axis_windows.resolve()
    if args.background_windows:
        profiles[1]["IBIS_VBA_FORM_BACKGROUND_RESULT"] = args.background_windows.resolve()
    if args.modal_new:
        profiles[0]["IBIS_VBA_MODAL_NEW_RESULT"] = (args.modal_new_mac or args.modal_new).resolve()
        profiles[1]["IBIS_VBA_MODAL_NEW_RESULT"] = args.modal_new.resolve()
    if args.modeless:
        for profile, capture in zip(profiles, args.modeless):
            profile["IBIS_VBA_MODELESS_RESULT"] = capture.resolve()
    if args.modeless_focus_windows:
        profiles[1]["IBIS_VBA_MODELESS_FOCUS_RESULT"] = args.modeless_focus_windows.resolve()
    if args.sort_moved:
        for profile in profiles:
            profile["IBIS_VBA_SORT_MOVED_EXCEL_RESULT"] = args.sort_moved.resolve()
    if args.date_captures:
        folder = args.date_captures.resolve()
        for profile in profiles:
            profile["IBIS_VBA_CLOCK_CONTEXT_WIN_RESULT"] = folder / "Clock3Win.xlsm"
            profile["IBIS_VBA_CLOCK_CONTEXT_MAC_RESULT"] = folder / "Clock3Mac.xlsm"
            profile["IBIS_VBA_JAPANESE_PICTURES_EXCEL_RESULT"] = folder / (
                "JapanWin.xlsm" if sys.platform == "win32" else "JapanMac.xlsm"
            )
    if args.automation_captures:
        folder = args.automation_captures.resolve()
        for profile, rich in zip(profiles, ("Rich2Mac.xlsm", "Rich2Win.xlsm")):
            for key, filename in {
                "DICTIONARY_RULES": "NativeDict.xlsm",
                "REFEDIT": "Picker3.xlsm",
                "RICH_CELL": rich,
                "MATRIX": "Mat19.xlsm",
                "TEXT_IMPORT": "text25/TextProbe.xlsm",
            }.items():
                profile[f"IBIS_VBA_{key}_EXCEL_RESULT"] = folder / filename
    required = {path for profile in profiles for path in profile.values()}
    months = root / "geometry"
    for locale in ("en_US", "de_DE", "fr_FR", "pt_BR"):
        required.add(months / f"Months{locale}.xlsm")
    missing = sorted(path for path in required if not path.is_file())
    if missing:
        parser.error("Missing captures:\n" + "\n".join(map(str, missing)))

    # Do not inherit optional probe generation paths or unrelated oracle settings.
    env = {key: value for key, value in os.environ.items() if not key.startswith("IBIS_VBA_")}
    mode = "--ignored" if args.ignored_only else "--include-ignored"
    command = (
        [str(args.test_binary.resolve()), mode]
        if args.test_binary else
        ["cargo", "--config", "profile.test.package.ibis-office-xlsx.incremental=false",
         "--config", "profile.test.package.ibis-office-xlsx.debug=0",
         "test", "--locked", "-p", "ibis-office-xlsx", "--lib", "--", mode]
    )
    failed = []
    for label, profile in zip(("Mac", "Windows"), profiles):
        print(f"Comparing saved {label} results with the local runtime", flush=True)
        result = subprocess.run(
            command,
            env={**env, **profile, "IBIS_VBA_MAC_MONTHS_DIR": months},
            cwd=ROOT,
            check=False,
        )
        if result.returncode:
            failed.append(f"{label} (exit {result.returncode})")
    if failed:
        raise SystemExit("Failed capture profiles: " + ", ".join(failed))


if __name__ == "__main__":
    main()
