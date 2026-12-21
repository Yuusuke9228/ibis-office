#!/usr/bin/env python3
# SPDX-License-Identifier: AGPL-3.0-only
"""Check the startup comparator without launching the desktop application."""

from pathlib import Path
import runpy
import unittest

parse = runpy.run_path(str(Path(__file__).with_name("compare-vba-startup.py")))["parse_stages"]


def timing(*entries):
    return b"".join(b"ibisOffice timing: " + entry + b"\r\n" for entry in entries)


class StartupTiming(unittest.TestCase):
    blank = timing(b"first-frame 101.2", b"second-frame 123.4")

    def test_baseline_without_vba_instrumentation(self):
        self.assertEqual(parse(self.blank, False), {"first-frame": 101.2, "second-frame": 123.4})

    def test_document_requires_its_own_frames(self):
        with self.assertRaisesRegex(ValueError, "loaded"):
            parse(self.blank, True)

    def test_partial_preparation_cannot_be_reported_as_zero(self):
        with self.assertRaisesRegex(ValueError, "Incomplete VBA"):
            parse(self.blank + timing(b"vba-start 1"), False)

    def test_document_and_vba_timing(self):
        log = self.blank + timing(b"vba-start 104.1", b"vba-ready 105.7", b"loaded 110",
                                  b"document-frame 120", b"document-second-frame 130")
        result = parse(log, True)
        self.assertEqual(result["vba-duration"], 1.6)
        self.assertEqual(result["document-frame"], 120)


if __name__ == "__main__":
    unittest.main()
