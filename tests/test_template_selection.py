"""Test template selection logic: verify correct template for all meaningful date boundaries.

Test cases cover every meaningful date boundary across the current year and next year.
"""

import os
from datetime import date, timedelta
from pathlib import Path
import sys

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))


class TestTemplateSelection:
    """Test date-driven template selection logic."""

    # ── Class-level setup ─────────────────────────────────────────────────────

    @classmethod
    def setup_class(cls):
        """Import selector functions and verify the template directory is accessible."""
        try:
            from ppt_agent.config import TEMPLATE_DIR
            cls.template_dir = TEMPLATE_DIR
        except Exception as e:
            pytest.skip(f"Cannot import TEMPLATE_DIR: {e}")

        try:
            from ppt_agent.template_selector import (
                select_template,
                _is_ac,
                _is_christmas,
                _is_first_sunday,
            )
            cls.select_template = staticmethod(select_template)
            cls._is_ac = staticmethod(_is_ac)
            cls._is_christmas = staticmethod(_is_christmas)
            cls._is_first_sunday = staticmethod(_is_first_sunday)
        except Exception as e:
            pytest.skip(f"Cannot import template_selector functions: {e}")

        if not os.path.isdir(cls.template_dir):
            pytest.skip(f"Template directory not found at {cls.template_dir}")

        try:
            cls.templates = sorted(
                os.path.join(cls.template_dir, f)
                for f in os.listdir(cls.template_dir)
                if f.endswith(".pptx")
            )
        except Exception as e:
            pytest.skip(f"Error listing template files: {e}")

        if not cls.templates:
            pytest.skip(f"No .pptx templates found in {cls.template_dir}")

    # ── Helpers ───────────────────────────────────────────────────────────────

    @staticmethod
    def _first_sunday_of_month(year, month):
        """Return the first Sunday (weekday==6) of the given month."""
        d = date(year, month, 1)
        while d.weekday() != 6:
            d += timedelta(days=1)
        return d

    @staticmethod
    def _all_sundays_in_year(year):
        """Return all Sundays in a calendar year."""
        d = date(year, 1, 1)
        while d.weekday() != 6:
            d += timedelta(days=1)
        sundays = []
        while d.year == year:
            sundays.append(d)
            d += timedelta(days=7)
        return sundays

    # ── Tests ─────────────────────────────────────────────────────────────────

    def test_first_sunday_of_every_month_selects_ac(self):
        """First Sunday of each month should use an AC template (all 12 months, current year)."""
        failed = []
        year = date.today().year
        for month in range(1, 13):
            sunday = self._first_sunday_of_month(year, month)
            # Skip Dec 11-25 — Christmas overrides AC
            if sunday.month == 12 and 11 <= sunday.day <= 25:
                continue
            try:
                selected = self.select_template(False, sunday, self.template_dir)
                if not self._is_ac(selected):
                    failed.append(
                        f"First Sunday of {year}-{month:02d} ({sunday}) "
                        f"→ non-AC template: {os.path.basename(selected)}"
                    )
            except Exception as e:
                failed.append(f"Exception on {sunday}: {e}")
        assert not failed, "AC template failures:\n" + "\n".join(failed)

    def test_christmas_season_dec_11_to_25(self):
        """Any date Dec 11-25 should select a Christmas template."""
        failed = []
        for year in (date.today().year, date.today().year + 1):
            for day in (11, 15, 18, 20, 25):
                d = date(year, 12, day)
                try:
                    selected = self.select_template(False, d, self.template_dir)
                    if not self._is_christmas(selected):
                        failed.append(
                            f"Dec {day} {year} → non-Christmas template: "
                            f"{os.path.basename(selected)}"
                        )
                except Exception as e:
                    failed.append(f"Exception on Dec {day} {year}: {e}")
        assert not failed, "Christmas template failures:\n" + "\n".join(failed)

    def test_dec_10_is_not_christmas(self):
        """Dec 10 is just outside the Christmas window — must use regular template."""
        year = date.today().year
        d = date(year, 12, 10)
        selected = self.select_template(False, d, self.template_dir)
        assert not self._is_christmas(selected), (
            f"Dec 10 {year} should NOT use Christmas template; "
            f"got {os.path.basename(selected)}"
        )

    def test_dec_26_is_not_christmas(self):
        """Dec 26 is after the Christmas window — must not use Christmas template."""
        year = date.today().year
        d = date(year, 12, 26)
        selected = self.select_template(False, d, self.template_dir)
        assert not self._is_christmas(selected), (
            f"Dec 26 {year} should NOT use Christmas template; "
            f"got {os.path.basename(selected)}"
        )

    def test_dec_28_is_not_christmas(self):
        """Dec 28 is well after Christmas — must not use Christmas template."""
        year = date.today().year
        d = date(year, 12, 28)
        selected = self.select_template(False, d, self.template_dir)
        assert not self._is_christmas(selected), (
            f"Dec 28 {year} should NOT use Christmas template; "
            f"got {os.path.basename(selected)}"
        )

    def test_christmas_overrides_ac_on_first_sunday(self):
        """When Dec 11-25 falls on a first Sunday, Christmas takes priority over AC."""
        # Search the next 14 years for a Dec that starts with its 1st Sunday in 11-25
        for year in range(date.today().year, date.today().year + 14):
            first_sun = self._first_sunday_of_month(year, 12)
            if 11 <= first_sun.day <= 25:
                selected = self.select_template(False, first_sun, self.template_dir)
                assert self._is_christmas(selected), (
                    f"Dec {first_sun.day} {year} is both first Sunday and Christmas season; "
                    f"Christmas should win — got {os.path.basename(selected)}"
                )
                return  # One case is enough
        pytest.skip("No year found in 2026-2039 where Dec's first Sunday falls in Dec 11-25")

    def test_regular_mid_month_sunday_not_special(self):
        """A mid-month Sunday (not first, not Dec 11-25) should use a regular template."""
        failed = []
        year = date.today().year
        for month in range(1, 12):  # Jan–Nov to avoid December complexity
            # Second or third Sunday of each month (day > 7, so definitely not first)
            d = self._first_sunday_of_month(year, month) + timedelta(days=14)
            assert d.day > 7  # sanity: truly not the first Sunday
            try:
                selected = self.select_template(False, d, self.template_dir)
                if self._is_ac(selected) or self._is_christmas(selected):
                    failed.append(
                        f"Regular Sunday {d} → special template: "
                        f"{os.path.basename(selected)}"
                    )
            except Exception as e:
                failed.append(f"Exception on {d}: {e}")
        assert not failed, "Regular template failures:\n" + "\n".join(failed)

    def test_jan_1_sunday_selects_ac(self):
        """Jan 1 on a Sunday is the first Sunday of January → AC template."""
        for year in range(date.today().year, date.today().year + 7):
            if date(year, 1, 1).weekday() == 6:
                selected = self.select_template(False, date(year, 1, 1), self.template_dir)
                assert self._is_ac(selected), (
                    f"Jan 1 {year} (Sunday) should use AC template; "
                    f"got {os.path.basename(selected)}"
                )
                return
        pytest.skip("No year in range has Jan 1 on a Sunday")

    def test_communion_flag_does_not_change_template_type(self):
        """has_communion=True must not change the template category, only the variant."""
        year = date.today().year
        first_sun = self._first_sunday_of_month(year, 3)  # March, away from Christmas
        sel_with = self.select_template(True, first_sun, self.template_dir)
        sel_without = self.select_template(False, first_sun, self.template_dir)
        # Both must be AC (or both not AC) — communion only selects a variant
        assert self._is_ac(sel_with) == self._is_ac(sel_without), (
            f"communion flag changed template type: "
            f"True→{os.path.basename(sel_with)}, False→{os.path.basename(sel_without)}"
        )

    def test_selected_template_is_existing_pptx(self):
        """Every selected template must be an existing .pptx file path."""
        failed = []
        year = date.today().year
        # Sample: first 8 Sundays of the year cover Jan & Feb boundaries
        for sunday in self._all_sundays_in_year(year)[:8]:
            try:
                selected = self.select_template(False, sunday, self.template_dir)
                if not os.path.isfile(selected):
                    failed.append(f"{sunday} → non-existent file: {selected}")
                elif not selected.endswith(".pptx"):
                    failed.append(f"{sunday} → not a .pptx file: {selected}")
            except Exception as e:
                failed.append(f"Exception on {sunday}: {e}")
        assert not failed, "Template path failures:\n" + "\n".join(failed)

    def test_leap_year_february_first_sunday(self):
        """First Sunday detection must work correctly in a leap-year February."""
        # Find a leap year in the near future
        for year in range(date.today().year, date.today().year + 8):
            if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0):
                first_sun = self._first_sunday_of_month(year, 2)
                assert self._is_first_sunday(first_sun), (
                    f"_is_first_sunday({first_sun}) returned False unexpectedly"
                )
                selected = self.select_template(False, first_sun, self.template_dir)
                assert self._is_ac(selected), (
                    f"Leap-year Feb first Sunday {first_sun} should use AC template; "
                    f"got {os.path.basename(selected)}"
                )
                return
        pytest.skip("No leap year found in range")
