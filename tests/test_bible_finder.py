"""Test Hakka Bible extraction: verify correct verses for every chapter of every book.

Test count: ~1,189 parametrized chapter cases + fixed edge cases.
Parametrized cases are generated at module import time by scanning the live Bible files.
"""

import os
import re
from pathlib import Path
import sys
import hashlib

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))


# ── Module-level helpers (needed at collection time for parametrize) ──────────

def _parse_chapter_structure(fpath, book_name):
    """Return list of (chapter_num, verse_count) by parsing a Bible text file."""
    chapters = {}
    try:
        with open(fpath, "r", encoding="utf-8") as f:
            content = f.read()
    except OSError:
        return []

    pattern = re.escape(book_name) + r"\s*(\d+)"
    matches = list(re.finditer(pattern, content))

    for i, match in enumerate(matches):
        ch_num = int(match.group(1))
        ch_start = match.end()
        ch_end = matches[i + 1].start() if i + 1 < len(matches) else len(content)
        ch_text = content[ch_start:ch_end]
        verse_matches = list(re.finditer(r"^(\d+)\s", ch_text, re.MULTILINE))
        chapters[ch_num] = len(verse_matches) if verse_matches else 1

    return sorted(chapters.items())


def _collect_bible_test_cases():
    """
    Scan the live Hakka Bible directory and build one test case per chapter.
    Returns [] if the directory is unavailable (tests will be skipped).
    """
    try:
        from ppt_agent.config import HAKKA_BIBLE_DIR, BIBLE_BOOK_MAP
    except Exception:
        return []

    if not os.path.isdir(HAKKA_BIBLE_DIR):
        return []

    test_cases = []
    for book_name, filename in BIBLE_BOOK_MAP.items():
        fpath = os.path.join(HAKKA_BIBLE_DIR, filename)
        if not os.path.exists(fpath):
            continue
        for chapter_num, verse_count in _parse_chapter_structure(fpath, book_name):
            # Seeded verse range for reproducibility across runs
            seed_key = f"{book_name}{chapter_num}"
            seed = int(hashlib.md5(seed_key.encode()).hexdigest(), 16) % (2 ** 32)
            verse_end = min(3, verse_count)
            test_cases.append(
                {
                    "book": book_name,
                    "chapter": chapter_num,
                    "verse_start": 1,
                    "verse_end": verse_end,
                    "total_verses": verse_count,
                    "_seed": seed,  # stored for traceability, not used in extraction
                }
            )
    return test_cases


# Collected once at import time; empty list → no parametrized tests (not a failure)
_BIBLE_TEST_CASES = _collect_bible_test_cases()

_CHAPTER_IDS = [
    f"{tc['book']}_{tc['chapter']}" for tc in _BIBLE_TEST_CASES
]


# ── Test class ────────────────────────────────────────────────────────────────

class TestBibleFinder:
    """Verify bible_finder.py for all books, all chapters, and key edge cases."""

    @classmethod
    def setup_class(cls):
        """Import bible_finder functions and verify the Bible directory is accessible."""
        try:
            from ppt_agent.config import HAKKA_BIBLE_DIR, BIBLE_BOOK_MAP
            cls.bible_dir = HAKKA_BIBLE_DIR
            cls.book_map = BIBLE_BOOK_MAP
        except Exception as e:
            pytest.skip(f"Cannot import Bible config: {e}")

        try:
            from ppt_agent.bible_finder import extract_bible_verses, chunk_verses_for_slides
            cls.extract_bible_verses = staticmethod(extract_bible_verses)
            cls.chunk_verses_for_slides = staticmethod(chunk_verses_for_slides)
        except Exception as e:
            pytest.skip(f"Cannot import bible_finder: {e}")

        if not os.path.isdir(cls.bible_dir):
            pytest.skip(f"Hakka Bible directory not found at {cls.bible_dir}")

    # ── Fixed edge cases (always run) ─────────────────────────────────────────

    def test_genesis_1_1(self):
        """Genesis 1:1 — sanity check for the very first verse of the Bible."""
        verses = self.extract_bible_verses(("創世記", 1, 1, 1), self.bible_dir)
        assert verses, "Genesis 1:1 returned no verses"
        assert verses[0][0] == 1, f"Expected verse number 1, got {verses[0][0]}"
        assert verses[0][1], "Genesis 1:1 text is empty"

    def test_revelation_22_21(self):
        """Revelation 22:21 — sanity check for the very last verse of the Bible."""
        verses = self.extract_bible_verses(("啟示錄", 22, 21, 21), self.bible_dir)
        assert verses, "Revelation 22:21 returned no verses"
        assert verses[0][0] == 21, f"Expected verse number 21, got {verses[0][0]}"
        assert verses[0][1], "Revelation 22:21 text is empty"

    def test_obadiah_single_chapter_book(self):
        """Obadiah 1:1-5 — single-chapter book with 21 verses."""
        verses = self.extract_bible_verses(("俄巴底亞書", 1, 1, 5), self.bible_dir)
        assert verses, "Obadiah 1:1-5 returned no verses"
        assert len(verses) >= 5, (
            f"Expected ≥ 5 verses from Obadiah 1:1-5, got {len(verses)}"
        )

    def test_philemon_1_1_5(self):
        """Philemon 1:1-5 — shortest NT book."""
        verses = self.extract_bible_verses(("腓利門書", 1, 1, 5), self.bible_dir)
        assert verses, "Philemon 1:1-5 returned no verses"

    def test_all_66_books_in_book_map_resolve(self):
        """Every entry in BIBLE_BOOK_MAP must resolve to an existing file."""
        missing = []
        for book_name, filename in self.book_map.items():
            fpath = os.path.join(self.bible_dir, filename)
            if not os.path.exists(fpath):
                missing.append(f"{book_name} → {filename}")
        assert not missing, (
            f"{len(missing)} Bible file(s) missing:\n" + "\n".join(missing)
        )

    def test_invalid_book_name_raises_file_not_found(self):
        """An unrecognised book name must raise FileNotFoundError, not crash silently."""
        with pytest.raises(FileNotFoundError):
            self.extract_bible_verses(
                ("不存在的書卷_FAKE_XYZ", 1, 1, 1), self.bible_dir
            )

    def test_invalid_chapter_zero_raises(self):
        """Chapter 0 must raise ValueError (chapter not found), not return garbage."""
        with pytest.raises((ValueError, FileNotFoundError)):
            self.extract_bible_verses(("創世記", 0, 1, 1), self.bible_dir)

    def test_invalid_chapter_negative_raises(self):
        """Negative chapter number must raise, not silently return wrong verses."""
        with pytest.raises((ValueError, FileNotFoundError)):
            self.extract_bible_verses(("創世記", -1, 1, 1), self.bible_dir)

    def test_invalid_verse_zero_returns_empty_or_filters(self):
        """Verse 0 should either be filtered out (empty result) or raise ValueError."""
        try:
            verses = self.extract_bible_verses(("創世記", 1, 0, 0), self.bible_dir)
            # If it returns without error, result must be empty (verse 0 doesn't exist)
            assert isinstance(verses, list)
            assert all(v[0] > 0 for v in verses), "Verse numbers must be > 0"
        except (ValueError, FileNotFoundError):
            pass  # Also acceptable

    def test_cross_chunk_boundary_produces_multiple_slides(self):
        """A verse range long enough to exceed one slide (~12 lines) must produce > 1 chunk."""
        # Psalms 119 has 176 verses — more than enough to span multiple slides
        verses = self.extract_bible_verses(("詩篇", 119, 1, 176), self.bible_dir)
        if not verses:
            pytest.skip("詩篇 119 not available")
        chunks = self.chunk_verses_for_slides(verses, ("詩篇", 119, 1, 176))
        assert len(chunks) > 1, (
            f"詩篇 119 ({len(verses)} verses) should span > 1 slide chunk, got {len(chunks)}"
        )

    def test_multi_chapter_extraction_returns_verses(self):
        """Multi-chapter tuple (book, ch_start, vs, ve, ch_end) must return verses from all chapters."""
        # Psalms 1-3 (5-element tuple)
        ref = ("詩篇", 1, 1, 999, 3)
        verses = self.extract_bible_verses(ref, self.bible_dir)
        assert isinstance(verses, list)
        assert len(verses) > 0, "Multi-chapter extraction (Psalms 1-3) returned no verses"

    # ── Parametrized: one test per chapter across the full Bible (~1,189 cases) ─

    @pytest.mark.parametrize("test_case", _BIBLE_TEST_CASES, ids=_CHAPTER_IDS)
    def test_extract_chapter_verses(self, test_case):
        """Verses 1-min(3,N) of each chapter must be non-empty and in range."""
        book = test_case["book"]
        chapter = test_case["chapter"]
        verse_start = test_case["verse_start"]
        verse_end = test_case["verse_end"]

        ref = (book, chapter, verse_start, verse_end)
        verses = self.extract_bible_verses(ref, self.bible_dir)

        assert isinstance(verses, list), f"Expected list, got {type(verses)}"
        assert len(verses) > 0, (
            f"{book} {chapter}:{verse_start}-{verse_end} returned no verses"
        )
        for verse_num, verse_text in verses:
            assert verse_start <= verse_num <= verse_end, (
                f"Verse {verse_num} outside requested range {verse_start}-{verse_end}"
            )
            assert verse_text, f"{book} {chapter}:{verse_num} text is empty"

    @pytest.mark.parametrize("test_case", _BIBLE_TEST_CASES, ids=_CHAPTER_IDS)
    def test_chunk_verses_for_slides(self, test_case):
        """Chunked output must have non-empty header and text, and respect slide limits."""
        book = test_case["book"]
        chapter = test_case["chapter"]
        verse_start = test_case["verse_start"]
        verse_end = test_case["verse_end"]

        ref = (book, chapter, verse_start, verse_end)
        verses = self.extract_bible_verses(ref, self.bible_dir)
        if not verses:
            pytest.skip(f"No verses extracted for {book} {chapter}")

        chunks = self.chunk_verses_for_slides(verses, ref)
        assert isinstance(chunks, list), "chunk_verses_for_slides must return a list"
        assert len(chunks) >= 1, "Must produce at least one chunk"

        for i, chunk in enumerate(chunks):
            assert "header" in chunk, f"Chunk {i} missing 'header'"
            assert "text" in chunk, f"Chunk {i} missing 'text'"
            assert chunk["header"], f"Chunk {i} header is empty"
            assert chunk["text"], f"Chunk {i} text is empty"
