"""
Unit tests for site code normalization, week label extraction,
and chronological file sorting.

Run with:  python -m pytest tests/ -v
"""
import sys
import os
import datetime
import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..'))

from tools.export_presta_tickets import normalize_site_code
from tools.process_tickets import extract_week, extract_date_from_filename


# ── normalize_site_code ────────────────────────────────────────────────────────

class TestNormalizeSiteCode:

    def test_strips_occ_suffix(self):
        assert normalize_site_code("TNZ123_OCC_CASABLANCA") == "TNZ123"

    def test_strips_bts_suffix(self):
        assert normalize_site_code("ASI071_BTS_504") == "ASI071"

    def test_strips_cass_suffix(self):
        assert normalize_site_code("FES012_CASS_TEST") == "FES012"

    def test_strips_any_suffix(self):
        assert normalize_site_code("RBA050_WHATEVER_SUFFIX") == "RBA050"

    def test_strips_leading_zero_4digit(self):
        assert normalize_site_code("CAS0123") == "CAS123"

    def test_strips_leading_zero_short(self):
        assert normalize_site_code("TNZ0071") == "TNZ071"

    def test_combined_suffix_and_leading_zero(self):
        # Strip suffix first → TNZ0123, then strip leading zero → TNZ123
        assert normalize_site_code("TNZ0123_OCC_CASA") == "TNZ123"

    def test_no_change_no_leading_zero(self):
        # AGA1004: suffix is 1004 (4 digits but no leading zero before 3 digits)
        assert normalize_site_code("AGA1004") == "AGA1004"

    def test_no_change_normal(self):
        assert normalize_site_code("TNZ123") == "TNZ123"

    def test_uppercase(self):
        assert normalize_site_code("tnz123") == "TNZ123"

    def test_strips_whitespace(self):
        assert normalize_site_code("  TNZ123  ") == "TNZ123"

    def test_empty_string(self):
        assert normalize_site_code("") == ""

    def test_none_string(self):
        assert normalize_site_code("None") == ""


# ── extract_date_from_filename ─────────────────────────────────────────────────

class TestExtractDateFromFilename:

    def _fname(self, dd, mm, yyyy):
        return f"TT en cours Orange maroc SD {dd:02d}_{mm:02d}_{yyyy}.xlsx"

    def test_normal_date(self):
        assert extract_date_from_filename(self._fname(8, 6, 2026)) == datetime.date(2026, 6, 8)

    def test_july_date(self):
        assert extract_date_from_filename(self._fname(13, 7, 2026)) == datetime.date(2026, 7, 13)

    def test_end_of_year(self):
        assert extract_date_from_filename(self._fname(29, 12, 2026)) == datetime.date(2026, 12, 29)

    def test_invalid_filename(self):
        assert extract_date_from_filename("no_date_here.xlsx") is None

    def test_invalid_date_values(self):
        # Month 13 doesn't exist
        assert extract_date_from_filename("TT en cours Orange maroc SD 01_13_2026.xlsx") is None


# ── extract_week ───────────────────────────────────────────────────────────────

class TestExtractWeek:

    def _fname(self, dd, mm, yyyy):
        return f"TT en cours Orange maroc SD {dd:02d}_{mm:02d}_{yyyy}.xlsx"

    def test_w23(self):
        # 2026-06-08: ISO week 24 → Orange W23
        assert extract_week(self._fname(8, 6, 2026)) == "W23"

    def test_w24(self):
        # 2026-06-15: ISO week 25 → Orange W24
        assert extract_week(self._fname(15, 6, 2026)) == "W24"

    def test_w28(self):
        # 2026-07-13: ISO week 29 → Orange W28
        assert extract_week(self._fname(13, 7, 2026)) == "W28"

    def test_year_rollover_iso_week_1(self):
        # 2027-01-04 is ISO week 1 of 2027.
        # Orange internal: use last week of 2026 (ISO week 53 or 52).
        # 2026-12-28 is in ISO week 53 of 2026? Let's verify:
        last_week = datetime.date(2026, 12, 28).isocalendar()[1]
        result = extract_week(self._fname(4, 1, 2027))
        assert result == f"W{last_week}"
        # Must NOT return W0
        assert result != "W0"

    def test_no_date_returns_wqq(self):
        assert extract_week("no_date_file.xlsx") == "W??"


# ── Chronological sort ─────────────────────────────────────────────────────────

class TestChronologicalSort:

    FILES = [
        "TT en cours Orange maroc SD 06_07_2026.xlsx",
        "TT en cours Orange maroc SD 08_06_2026.xlsx",
        "TT en cours Orange maroc SD 13_07_2026.xlsx",
        "TT en cours Orange maroc SD 15_06_2026.xlsx",
        "TT en cours Orange maroc SD 22_06_2026.xlsx",
        "TT en cours Orange maroc SD 29_06_2026.xlsx",
    ]

    EXPECTED = [
        "TT en cours Orange maroc SD 08_06_2026.xlsx",  # Jun 8
        "TT en cours Orange maroc SD 15_06_2026.xlsx",  # Jun 15
        "TT en cours Orange maroc SD 22_06_2026.xlsx",  # Jun 22
        "TT en cours Orange maroc SD 29_06_2026.xlsx",  # Jun 29
        "TT en cours Orange maroc SD 06_07_2026.xlsx",  # Jul 6
        "TT en cours Orange maroc SD 13_07_2026.xlsx",  # Jul 13
    ]

    def test_sort_order(self):
        sorted_files = sorted(
            self.FILES,
            key=lambda f: extract_date_from_filename(f) or datetime.date.max
        )
        assert sorted_files == self.EXPECTED

    def test_no_year_cross_confusion(self):
        """Files from different years must not get mixed up."""
        files = [
            "TT en cours Orange maroc SD 06_01_2027.xlsx",
            "TT en cours Orange maroc SD 29_12_2026.xlsx",
        ]
        sorted_files = sorted(
            files,
            key=lambda f: extract_date_from_filename(f) or datetime.date.max
        )
        assert sorted_files[0].endswith("29_12_2026.xlsx")
        assert sorted_files[1].endswith("06_01_2027.xlsx")

    def test_w1_next_year_appended_last(self):
        """
        W1 of 2027 must sort AFTER W52 of 2026, not before W23 of 2026.
        This was the broken behaviour when sorting by int(week_label[1:]).
        """
        files = [
            "TT en cours Orange maroc SD 08_06_2026.xlsx",   # W23
            "TT en cours Orange maroc SD 29_12_2026.xlsx",   # W52
            "TT en cours Orange maroc SD 05_01_2027.xlsx",   # W1 of 2027
        ]
        sorted_files = sorted(
            files,
            key=lambda f: extract_date_from_filename(f) or datetime.date.max
        )
        assert sorted_files[0].endswith("08_06_2026.xlsx")   # Jun 8 first
        assert sorted_files[1].endswith("29_12_2026.xlsx")   # Dec 29 second
        assert sorted_files[2].endswith("05_01_2027.xlsx")   # Jan 5 2027 last
