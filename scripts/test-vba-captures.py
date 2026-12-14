#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-only
"""Run the XLSX library tests against saved Excel results. Never launch Excel."""

import argparse
import os
from pathlib import Path
import subprocess


ROOT = Path(__file__).resolve().parents[1]


def fixtures(root, windows):
    geometry = root / "geometry"
    forms = root / "forms4"
    short, long = ("Win", "Windows") if windows else ("Mac", "Mac")
    earlier = root.parent / "vba-five-1128"
    manual = root.parent / "vba-parity-manual-1128"
    matrix = root.parent / "vba-auto-matrix-1128"
    integrated = manual / "WindowsIntegrated"
    paths = {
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
    root = parser.parse_args().directory.resolve()
    profiles = [fixtures(root, windows) for windows in (False, True)]
    required = {path for profile in profiles for path in profile.values()}
    months = root / "geometry"
    for locale in ("en_US", "de_DE", "fr_FR", "pt_BR"):
        required.add(months / f"Months{locale}.xlsm")
    missing = sorted(path for path in required if not path.is_file())
    if missing:
        parser.error("Missing captures:\n" + "\n".join(map(str, missing)))

    # Do not inherit optional probe generation paths or unrelated oracle settings.
    env = {key: value for key, value in os.environ.items() if not key.startswith("IBIS_VBA_")}
    for label, profile in zip(("Mac", "Windows"), profiles):
        print(f"Comparing saved {label} results with the local runtime", flush=True)
        subprocess.run(
            ["cargo", "--config", "profile.test.package.ibis-office-xlsx.incremental=false",
             "--config", "profile.test.package.ibis-office-xlsx.debug=0",
             "test", "--locked", "-p", "ibis-office-xlsx", "--lib", "--", "--include-ignored"],
            env={**env, **profile, "IBIS_VBA_MAC_MONTHS_DIR": months},
            cwd=ROOT,
            check=True,
        )


if __name__ == "__main__":
    main()
