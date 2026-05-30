"""Extract Hakka Bible verses from local text files and chunk them into slides."""

import os
import re
from .config import BIBLE_BOOK_MAP

# ── Slide-capacity estimation (geometry-based) ────────────────────────────────
# Calibrated from production templates (16:9, 10×5.625 in, 36 pt scripture font).
# reference.pptx is 4:3 (10×7.5 in) — do NOT use it for these constants.
#   Observed bible text-box: top=0, h=5_009_100, ins_t=ins_b=45_720
#   Available height = 5_009_100 − 91_440 = 4_917_660 EMU
#   At 36 pt × 1.2 spacing = 548_640 EMU/line → floor(4_917_660/548_640) = 8 lines
_SLIDE_H_EMU    = 5_143_500   # slide height (5.625 in, 16:9 widescreen)
_BOX_H_EMU      = 5_009_100   # observed bible text-box height in production templates
_BOX_W_EMU      = 8_791_200   # observed bible text-box width in production templates
_FONT_PT        = 36          # scripture font size (pt)
_LINE_SPACING   = 1.2         # 120 % line spacing
_INSET_V_EMU    = 45_720 * 2  # top+bottom bodyPr insets (45_720 EMU = 3.6 pt each)

_CHAR_W_EMU     = int(_FONT_PT * 12700)                        # CJK char ≈ 1em wide
_LINE_H_EMU     = int(_FONT_PT * 12700 * _LINE_SPACING)        # per display line
_CHARS_PER_LINE = max(1, _BOX_W_EMU // _CHAR_W_EMU)            # ~19 chars / line
_MAX_LINES      = (_BOX_H_EMU - _INSET_V_EMU) // _LINE_H_EMU  # 8 lines / slide


def _wrap_lines(text):
    """Estimate the number of wrapped display-lines for one line of CJK text."""
    return max(1, -(-len(text) // _CHARS_PER_LINE))  # ceiling division


def extract_bible_verses(ref_tuple, bible_dir):
    """
    Extract verses for a single reference tuple.
    ref_tuple: (book, chapter, verse_start, verse_end [, end_chapter])

    Returns a list of (verse_num, verse_text) tuples.
    """
    book = ref_tuple[0]
    chapter = ref_tuple[1]
    verse_start = ref_tuple[2]
    verse_end = ref_tuple[3]
    end_chapter = ref_tuple[4] if len(ref_tuple) > 4 else None

    filename = _find_bible_file(book, bible_dir)
    if not filename:
        raise FileNotFoundError(f"Cannot find Bible file for book: {book!r}")

    with open(filename, 'r', encoding='utf-8') as f:
        content = f.read()

    if end_chapter:
        # Multi-chapter reference – collect all verses from chapter..end_chapter
        verses = []
        for ch in range(chapter, end_chapter + 1):
            ch_text = _extract_chapter_text(content, book, ch)
            if ch_text:
                ch_verses = _parse_verses(ch_text)
                verses.extend(ch_verses)
        return verses
    else:
        ch_text = _extract_chapter_text(content, book, chapter)
        if not ch_text:
            raise ValueError(f"Chapter {chapter} not found in {book}")
        all_verses = _parse_verses(ch_text)
        # Filter to requested range
        if verse_end == 999:
            return all_verses
        return [(n, t) for n, t in all_verses
                if verse_start <= n <= verse_end]


def chunk_verses_for_slides(verses, ref_tuple):
    """
    Group verses into slide-sized chunks, fitting as many as possible per slide
    without the text box exceeding the slide height.
    Returns a list of dicts: {'header': str, 'text': str}
    """
    if not verses:
        return []

    book = ref_tuple[0]
    chapter = ref_tuple[1]
    end_chapter = ref_tuple[4] if len(ref_tuple) > 4 else None
    header = f"{book} {chapter}" if not end_chapter else f"{book} {chapter}-{end_chapter}"

    header_lines = _wrap_lines(header)  # header row always occupies first line(s)

    slides = []
    current_verses = []
    used_lines = header_lines

    for verse_num, verse_text in verses:
        line = f"{verse_num} {verse_text}"
        cost = _wrap_lines(line)

        # Flush when adding this verse would overflow the slide
        if current_verses and used_lines + cost > _MAX_LINES:
            slides.append({'header': header, 'text': '\n'.join(current_verses)})
            current_verses = []
            used_lines = header_lines

        current_verses.append(line)
        used_lines += cost

    if current_verses:
        slides.append({'header': header, 'text': '\n'.join(current_verses)})

    return slides


# ── Private helpers ───────────────────────────────────────────────────────────

def _find_bible_file(book_name, bible_dir):
    """Return full path to the Bible text file for book_name."""
    fname = BIBLE_BOOK_MAP.get(book_name)
    if fname:
        full = os.path.join(bible_dir, fname)
        if os.path.exists(full):
            return full

    # Fuzzy fallback: search by partial name
    book_lower = book_name.lower()
    for mapped_book, mapped_file in BIBLE_BOOK_MAP.items():
        if book_lower in mapped_book.lower() or mapped_book.lower() in book_lower:
            full = os.path.join(bible_dir, mapped_file)
            if os.path.exists(full):
                return full

    return None


def _extract_chapter_text(content, book_name, chapter):
    """
    Return the raw text of a single chapter.
    Chapter headers look like: '[BookName] [N]'
    """
    # Build pattern for this chapter header.
    # Allow 0 or more spaces between book name and chapter number,
    # and use a word-boundary assertion to avoid matching '9' inside '90'.
    ch_pattern = re.escape(book_name) + r'\s*' + str(chapter) + r'(?!\d)'
    next_ch_pattern = re.escape(book_name) + r'\s*' + str(chapter + 1) + r'(?!\d)'

    # Find the chapter start
    start_match = re.search(ch_pattern, content)
    if not start_match:
        return None

    start = start_match.end()

    # Find the next chapter start (or end of file)
    end_match = re.search(next_ch_pattern, content[start:])
    if end_match:
        end = start + end_match.start()
        return content[start:end]
    else:
        return content[start:]


def _parse_verses(chapter_text):
    """
    Parse verse text from a chapter block.

    Handles two formats found in Hakka Bible files:
      A) Number + space + text:  '1 text  2 text'   (e.g. Matthew)
      B) Number + text directly: '1text  2text'      (e.g. Exodus)
    Both formats may appear in the same chapter.

    Dash-only verses (e.g. '1 -') mark verse ranges where content is merged
    into the next verse. We record the dash verse's number so that callers
    requesting that verse number still find the merged text under the next
    real verse.

    If a chapter begins with text before any verse number, that text is
    assigned to verse 1 (some chapters omit the leading '1' marker).

    Returns list of (verse_num, verse_text).
    """
    # Normalise whitespace: collapse multiple spaces/newlines into double-space
    text = chapter_text.strip()
    text = re.sub(r'\n+', '  ', text)
    text = re.sub(r'\s{3,}', '  ', text)

    # Split on verse boundaries: 1+ spaces followed by 1-3 digits not followed
    # by another digit, colon, or period (to avoid splitting on mid-verse numbers
    # like chapter:verse references or decimals).
    # Handles both format A ('  2 text') and B (' 2text' / single-space boundary).
    parts = re.split(r'\s+(?=\d{1,3}(?!\d)(?![:.]))', text)

    raw = []   # list of (verse_num, verse_text) including dash entries
    for part in parts:
        part = part.strip()
        if not part:
            continue
        m = re.match(r'^(\d+)\s*(.*)', part, re.DOTALL)
        if m:
            verse_num = int(m.group(1))
            verse_text = re.sub(r'\s+', ' ', m.group(2).strip())
            raw.append((verse_num, verse_text))
        else:
            # No leading verse number — text before the first numbered verse.
            # Assign to verse 1 (implicit leading verse in some chapters).
            verse_text = re.sub(r'\s+', ' ', part.strip())
            if verse_text:
                raw.append((1, verse_text))

    # Resolve dash placeholders: a dash verse means its content is merged into
    # the next real verse. We re-emit it under the dash verse's own number so
    # that filtering by verse number works correctly.
    verses = []
    pending_dash_nums = []   # verse numbers whose content was '- '
    for verse_num, verse_text in raw:
        is_dash = verse_text in ('-', '- ')
        if is_dash:
            pending_dash_nums.append(verse_num)
        else:
            # Emit under all pending dash numbers first, then under own number
            for dash_num in pending_dash_nums:
                verses.append((dash_num, verse_text))
            pending_dash_nums = []
            verses.append((verse_num, verse_text))

    return verses
