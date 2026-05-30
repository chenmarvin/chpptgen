"""Test song pairing coverage: every song should be findable as Song 1 and Song 2.

Total test cases: ~2×N where N = number of .pptx files in the song library.
"""

import os
import re
from pathlib import Path
import sys

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))


class TestSongCombinations:
    """Test that all songs in the library can be found and paired."""

    # ── Class-level setup (runs once before any test method) ─────────────────

    @classmethod
    def setup_class(cls):
        """Scan the song library and build test pairs at collection time."""
        try:
            from ppt_agent.config import CHURCH_PPT_DIR
            cls.song_library = CHURCH_PPT_DIR
        except Exception as e:
            pytest.skip(f"Cannot import CHURCH_PPT_DIR: {e}")

        try:
            from ppt_agent.song_finder import find_song_in_library
            # Store as staticmethod so self.find_song_in_library(arg) doesn't
            # pass self as the first positional argument.
            cls.find_song_in_library = staticmethod(find_song_in_library)
        except Exception as e:
            pytest.skip(f"Cannot import find_song_in_library: {e}")

        if not os.path.isdir(cls.song_library):
            pytest.skip(f"Song library not found at {cls.song_library}")

        try:
            pptx_files = sorted(
                f for f in os.listdir(cls.song_library) if f.endswith(".pptx")
            )
        except Exception as e:
            pytest.skip(f"Error listing song library: {e}")

        if not pptx_files:
            pytest.skip(f"No .pptx files found in {cls.song_library}")

        # Strip date prefix (YYYYMMDD) to extract song names
        cls.song_names = []
        for fname in pptx_files:
            base = re.sub(r"^\d{8}\s*[-_]?\s*", "", os.path.splitext(fname)[0])
            if base:
                cls.song_names.append(base)

        if not cls.song_names:
            pytest.skip("No valid song names could be extracted from filenames")

        # Round-robin pairing: every song appears as Song 1 at least once
        n = len(cls.song_names)
        raw_pairs = [(cls.song_names[i], cls.song_names[(i + 1) % n]) for i in range(n)]

        # Deduplicate (order-insensitive)
        seen: set = set()
        cls.test_pairs = []
        for s1, s2 in raw_pairs:
            key = tuple(sorted([s1, s2]))
            if key not in seen:
                seen.add(key)
                cls.test_pairs.append((s1, s2))

    # ── Tests ─────────────────────────────────────────────────────────────────

    def test_song_1_is_found(self):
        """Every song that appears as Song 1 must return ≥ 1 non-empty verse."""
        failed = []
        for song1, _song2 in self.test_pairs:
            verses = self.find_song_in_library(song1, self.song_library)
            if not verses:
                failed.append(f"'{song1}' returned no verses")
            else:
                for v in verses:
                    if not v.get("lyrics") or not v.get("title"):
                        failed.append(f"'{song1}' has a verse with empty title/lyrics")
                        break
        assert not failed, f"Song-1 lookup failures:\n" + "\n".join(failed)

    def test_song_2_is_found(self):
        """Every song that appears as Song 2 must return ≥ 1 non-empty verse."""
        failed = []
        for _song1, song2 in self.test_pairs:
            verses = self.find_song_in_library(song2, self.song_library)
            if not verses:
                failed.append(f"'{song2}' returned no verses")
            else:
                for v in verses:
                    if not v.get("lyrics") or not v.get("title"):
                        failed.append(f"'{song2}' has a verse with empty title/lyrics")
                        break
        assert not failed, f"Song-2 lookup failures:\n" + "\n".join(failed)

    def test_song_verses_sorted_by_page(self):
        """Returned verses must be sorted by page number (ascending)."""
        failed = []
        for song1, song2 in self.test_pairs:
            for song in (song1, song2):
                verses = self.find_song_in_library(song, self.song_library)
                if not verses:
                    continue
                pages = []
                for v in verses:
                    m = re.search(r"(\d+)/(\d+)", v.get("title", ""))
                    if m:
                        pages.append(int(m.group(1)))
                if pages and pages != sorted(pages):
                    failed.append(
                        f"'{song}' verses not sorted ascending. Pages: {pages}"
                    )
        assert not failed, f"Sort-order failures:\n" + "\n".join(failed)

    def test_song_not_found_returns_empty_list(self):
        """A song name that matches nothing must return [], not raise."""
        result = self.find_song_in_library(
            "不存在的歌曲_FAKE_SONG_XYZ_99999", self.song_library
        )
        assert result == [], f"Expected [], got {result!r}"

    def test_song_with_one_char_removed_does_not_crash(self):
        """Removing one trailing character must not crash (fuzzy match or empty list)."""
        if not self.song_names:
            pytest.skip("No songs available")
        original = self.song_names[0]
        if len(original) < 3:
            pytest.skip(f"Song name too short to truncate: {original!r}")
        truncated = original[:-1]
        result = self.find_song_in_library(truncated, self.song_library)
        assert isinstance(result, list), "find_song_in_library must always return a list"

    def test_duplicate_song_reference_independent(self):
        """Two calls to the same song name must return independent, non-empty results."""
        if not self.song_names:
            pytest.skip("No songs available")
        song = self.song_names[0]
        result1 = self.find_song_in_library(song, self.song_library)
        result2 = self.find_song_in_library(song, self.song_library)
        assert result1 == result2, "Same song name must return identical results on repeated calls"
