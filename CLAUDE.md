# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What This Project Does

Automated Hakka-language church worship PPT generator (客語堂敬拜PPT生成器). Reads a weekly church bulletin (DOCX), extracts song names and Bible references, fuzzy-matches them against a Google Drive song library and Hakka Bible text files, selects a PPT template, assembles the final presentation, and optionally sends it via email.

## Running the Project

**GUI (interactive, recommended):**
```bash
python3 gui.py
# or equivalently:
python3 chpptbuilder.py
```

**CLI (automated, headless):**
```bash
python3 run.py
```

**Dependencies:**
```bash
pip install python-pptx python-docx anthropic PySide6 lxml
```

## Architecture & Data Flow

### Pipeline (run.py / GenerateThread in gui.py)
```
docx_parser.py       → Find closest Sunday bulletin (YYYYMMDD恩霖堂週報.docx), parse songs/bible refs/sermon info
song_finder.py       → Fuzzy-match song names against .pptx files in song library; extract verse slides
bible_finder.py      → Extract Hakka Bible verses from .txt files; chunk into slide-sized pieces
template_selector.py → Pick template (Christmas / AC / regular) based on date + communion + apostles_creed flags
ppt_builder.py       → Clone template, reorder slides, inject content, auto-fit text
email_sender.py      → (optional) Send generated PPT via Gmail SMTP
```

### Key module responsibilities

- **`ppt_agent/config.py`** — All Google Drive paths and the Chinese→English Bible book name map. Change mount point here if `/mnt/g/` changes.
- **`ppt_agent/docx_parser.py`** — Regex-based bulletin parser. Expects a specific table structure; brittle to bulletin format changes.
- **`ppt_agent/song_finder.py`** — Two-stage fuzzy match: filename pre-filter → `SequenceMatcher` slide-content similarity (default threshold 70%). Returns verse slides sorted by page number.
- **`ppt_agent/bible_finder.py`** — Parses chapter/verse from Hakka Bible `.txt` files. Chunks verses into slides using CJK character-width geometry (~19 chars/line, ~12 lines/slide in EMU units).
- **`ppt_agent/template_selector.py`** — Rule-based: Dec 11–25 → Christmas; first Sunday → AC template; otherwise latest non-AC template.
- **`ppt_agent/ppt_builder.py`** — Core engine. Locates section dividers (「以揚聲讚美」/「以領受真道」/「以回應奉獻」), duplicates reference slides for extra songs/verses, updates text, auto-shrinks font to prevent wrapping. Handles locked files (PermissionError → saves as `_new` suffix).
- **`gui.py`** — PySide6 multi-threaded GUI. Worker threads: `ParseThread`, `GenerateThread`, `SongRecommendThread` (calls Anthropic Claude Haiku), `EmailThread`.

### AI integration
`SongRecommendThread` catalogs all songs in the library (name + first 80 chars of lyrics), sends them to `claude-haiku-4-5-20251001` with the sermon topic, and parses a JSON list of 2 recommended songs from the response. Strips markdown code fences before JSON parsing.

## Environment Configuration

All credentials live in `.env` (never commit):
- `ANTHROPIC_API_KEY` — Claude API key
- `EMAIL_SMTP_HOST`, `EMAIL_SMTP_PORT`, `EMAIL_SENDER`, `EMAIL_PASSWORD`, `EMAIL_RECIPIENTS` — Gmail SMTP (App Password required; 2-step verification must be enabled)

## Google Drive Layout

All paths are defined in `ppt_agent/config.py` under `/mnt/g/我的雲端硬碟/Church/`:
- `Church PPT/` — Song library (`.pptx` files; filenames include dates for recency sorting)
- `Church PPT/客語堂ppt-templates/` — PPT templates (AC, Christmas, regular)
- `Church PPT/客語堂PPT/` — Output directory for generated PPTs
- `Church PPT/客語堂PPT/test-reports/` — Failure DOCX reports from test runs (auto-created)
- `Hakka Bible/` — Bible text files named `NN-BookName.txt`

## Important Constraints

- **Bulletin format is brittle**: `docx_parser.py` uses regex against a specific table structure. If the church changes bulletin formatting, parsers need updating.
- **Song library filenames encode dates**: Template selector and song finder rely on lexicographic sort of filenames (YYYYMMDD prefix) to find "most recent."
- **WSL2 environment**: Project runs on WSL2 with Google Drive mounted at `/mnt/g/`. Chinese input uses fcitx5 (tested via `zhuyin_test.py`).
- **Test suite**: See `/tests/` directory. Run with `pytest tests/` — see Testing section below for full details.

---

## Testing

### Philosophy

Tests are regression-oriented: run them whenever a module changes to confirm no existing behaviour is broken. Claude Code is expected to:

1. **Auto-generate test case data** by reading the live song library and Hakka Bible files at test collection time — do not hardcode filenames or chapter counts.
2. **Infer and add edge cases** beyond what is explicitly described here. If you spot a boundary condition not listed, add a test for it and document it with a comment.
3. **Stay silent on success** — print only a single summary line, e.g. `✅ All 1,412 tests passed [2026-04-17 09:30 TST]`.
4. **Write a DOCX failure report** to Google Drive on any failure — never swallow failures silently.

### Running the Tests

```bash
# Full suite
pytest tests/ -v

# Individual modules
pytest tests/test_song_combinations.py -v
pytest tests/test_template_selection.py -v
pytest tests/test_bible_finder.py -v

# Install test dependencies
pip install pytest python-docx --break-system-packages
```

### Test Modules

#### `tests/test_song_combinations.py` — Song Pairing Coverage

**Goal:** Verify that `song_finder.py` correctly extracts and returns slides for any two-song combination that could appear in a Sunday bulletin.

**Test case generation (do this at collection time, not hardcoded):**
- Scan the live song library at `Church PPT/` to get the full list of song `.pptx` files.
- Build a representative sample such that every song appears **at least once as Song 1** and **at least once as Song 2**.
- Use a round-robin pairing algorithm: pair song[i] (as Song 1) with song[i+1 mod N] (as Song 2), then pair song[i+1 mod N] (as Song 1) with song[i] (as Song 2), deduplicated.
- Total cases ≈ 2×N where N = library size.

**Pass criterion per case:**
- `song_finder.find_song(song1_name)` returns ≥ 1 slide.
- `song_finder.find_song(song2_name)` returns ≥ 1 slide.
- Returned slides are sorted by page number (ascending).
- No slide content is empty or None.

**Additional edge cases to infer and add:**
- Song name with minor typo / extra whitespace (fuzzy match should still succeed at ≥ 70% threshold).
- Song name that matches zero files (expect graceful failure, not crash).
- Two songs that resolve to the same `.pptx` file (should return slides for both independently).

---

#### `tests/test_template_selection.py` — Date-Driven Template Logic

**Goal:** Verify that `template_selector.py` returns the correct template for every meaningful date boundary across a full calendar year.

**Test case grid (generate programmatically for the current year + next year):**

| Condition | Expected template | Key dates to test |
|---|---|---|
| First Sunday of any month | AC template | First Sunday of all 12 months |
| Dec 11–25 (inclusive) | Christmas template | Dec 11, Dec 15, Dec 18, Dec 25 |
| Dec 26 onward | Regular template | Dec 26, Dec 28 |
| Dec 10 (just before Christmas window) | Regular template | Dec 10 |
| All other Sundays | Regular (latest) template | Mid-month Sundays for all 12 months |

**Additional edge cases:**
- Dec 11 falls on a Sunday AND is the first Sunday of December → Christmas takes priority over AC.
- Dec 25 falls on a Sunday → Christmas template, not AC (even if first Sunday).
- Jan 1 falls on a Sunday → AC template (first Sunday of January).
- Leap year Feb: ensure first Sunday detection is correct.
- `communion=True` and `apostles_creed=True` flags do not override template type; test that these flags pass through correctly to the output without changing template selection logic.

**Pass criterion:** Returned template filename matches the expected category (AC / Christmas / regular). Use substring matching on filename, not exact match, since filenames include dates.

---

#### `tests/test_bible_finder.py` — Hakka Bible Extraction

**Goal:** Verify that `bible_finder.py` correctly extracts the right Hakka text for every chapter of every book of the Bible.

**Test case generation (do this at collection time):**
- Scan `Hakka Bible/` directory to discover all available `.txt` files and their chapter/verse structure.
- For **every chapter** in every book (~1,189 chapters total), generate one test case:
  - Select a random but **seeded** verse range within that chapter (seed = `hash(book_name + str(chapter_number)) % 2**32` for reproducibility across runs).
  - Verse range: 1 to min(3, total_verses_in_chapter) — short enough to be fast, long enough to be meaningful.
- Additionally generate the fixed edge-case suite below.

**Fixed edge cases (always run, regardless of library state):**

| Case | Description |
|---|---|
| Single-verse chapter | A chapter with only one verse (e.g. Obadiah has 1 chapter, 21 verses — test verse 21 alone) |
| Last verse of a book | Final verse of the final chapter of several books |
| Cross-chunk boundary | A verse range long enough to span two slide chunks (~12 lines each) |
| First verse of Genesis | 創世記 1:1 — sanity check for the very first entry |
| Last verse of Revelation | 啟示錄 22:21 — sanity check for the very last entry |
| Book referenced by Chinese name | Confirm Chinese→English book name map in `config.py` resolves correctly for all 66 books |
| Invalid book name | Expect graceful failure (return empty / raise known exception), not crash |
| Invalid chapter number (0, negative, beyond max) | Expect graceful failure |
| Invalid verse number (0, beyond chapter max) | Expect graceful failure |

**Pass criterion per case:**
- Returned text is non-empty.
- Returned text contains the expected verse number marker (format depends on `.txt` file structure — inspect at collection time).
- Returned text does not bleed into adjacent chapters.
- Slide chunks do not exceed the CJK geometry limits (~19 chars/line, ~12 lines/slide).

---

### Test Reporting

**On success:** Print one line to stdout only:
```
✅ All 1,412 tests passed [2026-04-17 09:30 TST]
```
No files written. No noise.

**On any failure:** Generate a timestamped DOCX report and save it to:
```
/mnt/g/我的雲端硬碟/Church/Church PPT/客語堂PPT/test-reports/
YYYYMMDD_HHMMSS_test-report.docx
```

**DOCX report structure:**
1. **Executive Summary** — Total tests run, passed, failed. Timestamp. Python and library versions.
2. **Failed Cases by Module** — For each failure: test ID, inputs supplied, expected output, actual output, exception traceback if any.
3. **Full Log Appendix** — Complete pytest output, verbatim.

The report is written using `python-docx`. Use heading styles (Heading 1/2/3), a summary table at the top, and monospace font for tracebacks. Write the report via a custom `pytest` plugin (`conftest.py`) that hooks into `pytest_terminal_summary`.

**Never suppress or skip writing the report** if Google Drive is unmounted — in that case, fall back to writing the report to `/temp/test-reports/` and print a warning to stderr.

---

### Adding New Tests

When a module changes significantly, Claude Code should:
1. Re-read this section of CLAUDE.md.
2. Identify which test module(s) are affected.
3. Add new cases covering the changed behaviour.
4. Do **not** delete existing cases unless the behaviour they test has been intentionally removed.
5. Update the test count comment at the top of the affected test file.
