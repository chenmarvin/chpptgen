"""Search the PPT library for Hakka worship song lyrics."""

import os
import re
from difflib import SequenceMatcher
from pptx import Presentation

_SONG_SIMILARITY_THRESHOLD = 0.70


def _similarity(a, b):
    """Return 0-1 similarity ratio between two strings (case-insensitive)."""
    return SequenceMatcher(None, a.lower(), b.lower()).ratio()


def find_song_in_library(song_name, library_dir, log_cb=None,
                         threshold=_SONG_SIMILARITY_THRESHOLD):
    """
    Search .pptx files under library_dir for slides matching song_name.

    Two-stage similarity search:
      1. Filename pre-filter — only open files whose stripped name meets the
         threshold similarity to song_name.  Falls back to all .pptx files
         when no filename qualifies.
      2. Slide-content filter — within each opened file, match slide titles
         using the same threshold.

    From all matched files, only the single most-recent one (by sorted
    filename, which starts with a date string) is used as the source.

    Returns a list of dicts, one per verse slide:
        {'title': str, 'lyrics': str}
    sorted by page number.  Returns [] if not found.
    """
    all_pptx = sorted(f for f in os.listdir(library_dir) if f.endswith('.pptx'))

    # ── Stage 1: filename similarity pre-filter ───────────────────────────────
    def _fname_matches(fname):
        # Remove date prefix like "20240101 " or "20240101-" before comparing
        base = re.sub(r'^\d{8}\s*[-_]?\s*', '', os.path.splitext(fname)[0])
        if not base:
            return False
        return (song_name in base
                or base in song_name
                or _similarity(base, song_name) >= threshold)

    shortlist = [f for f in all_pptx if _fname_matches(f)]
    # Fall back to all files when no filename matches (song may be inside a
    # multi-song file whose name doesn't reflect individual song titles)
    search_list = shortlist if shortlist else all_pptx

    # ── Stage 2: slide-content similarity filter ──────────────────────────────
    candidates = {}  # filename -> (list of verse dicts, matched_title, similarity)
    for fname in search_list:
        fpath = os.path.join(library_dir, fname)
        try:
            prs = Presentation(fpath)
        except Exception:
            continue
        verses, matched_title, sim = _extract_song_from_prs(prs, song_name, threshold)
        if verses:
            candidates[fname] = (verses, matched_title, sim)

    if not candidates:
        return []

    # Use only the single most-recent matching file (filenames start with a date)
    best_fname = sorted(candidates.keys())[-1]
    verses, matched_title, sim = candidates[best_fname]

    if log_cb:
        label = "完全符合" if matched_title == song_name else "相似符合"
        log_cb(f"    {label}：「{matched_title}」（相似度 {sim:.1%}）")

    return verses


def _extract_song_from_prs(prs, song_name, threshold=_SONG_SIMILARITY_THRESHOLD):
    """
    Return (verse_slides, matched_title, best_similarity) for song_name
    from a Presentation object.  Returns ([], '', 0.0) if not found.
    """
    verse_slides = []
    best_title = ''
    best_sim = 0.0

    for slide in prs.slides:
        title_text, lyrics_text = _get_song_slide_parts(slide)
        if title_text is None:
            continue

        # Normalise: strip page number suffix like '1/2', '2/3' etc.
        bare_title = re.sub(r'\s*\d+/\d+\s*$', '', title_text).strip()
        sim = _similarity(bare_title, song_name)

        if (bare_title == song_name
                or song_name in bare_title
                or sim >= threshold):
            # Track the best-matching title for logging
            if sim > best_sim or not best_title:
                best_sim = sim
                best_title = bare_title
            # Extract page number for sorting
            m = re.search(r'(\d+)/(\d+)\s*$', title_text)
            page = int(m.group(1)) if m else 0
            verse_slides.append({
                'title': title_text,
                'lyrics': lyrics_text,
                'page': page,
            })

    if not verse_slides:
        return [], '', 0.0

    verse_slides.sort(key=lambda v: v['page'])
    for v in verse_slides:
        del v['page']
    return verse_slides, best_title, best_sim


def list_all_songs(library_dir, progress_cb=None):
    """
    Scan all .pptx files in library_dir and return a list of unique song entries:
        [{'name': str, 'first_verse': str}, ...]

    progress_cb(msg) is called with status strings if provided.
    """
    catalog = {}  # name -> first_verse text

    pptx_files = sorted(f for f in os.listdir(library_dir) if f.endswith('.pptx'))
    if progress_cb:
        progress_cb(f"  掃描 {len(pptx_files)} 個 PPT 檔案...")

    for fname in pptx_files:
        fpath = os.path.join(library_dir, fname)
        try:
            prs = Presentation(fpath)
        except Exception:
            continue

        for slide in prs.slides:
            title_text, lyrics_text = _get_song_slide_parts(slide)
            if title_text is None:
                continue
            bare_name = re.sub(r'\s*\d+/\d+\s*$', '', title_text).strip()
            if not bare_name:
                continue
            # Only keep the first verse (page 1) for each song name
            m = re.search(r'(\d+)/\d+\s*$', title_text)
            page = int(m.group(1)) if m else 0
            if bare_name not in catalog or page == 1:
                catalog[bare_name] = lyrics_text

    if progress_cb:
        progress_cb(f"  找到 {len(catalog)} 首詩歌")

    return [{'name': name, 'first_verse': verse} for name, verse in catalog.items()]


def _get_song_slide_parts(slide):
    """
    For a song slide return (title_text, lyrics_text).
    Title is the SHORT non-empty text box (contains song name, optionally N/M).
    Lyrics is the LONGER non-empty text box.
    Returns (None, None) if the slide doesn't look like a song slide.
    """
    # Ignore empty/whitespace-only text boxes (decorative placeholders)
    text_shapes = [s for s in slide.shapes
                   if s.has_text_frame and s.text_frame.text.strip()]

    # Need at least a title box and a lyrics box
    if len(text_shapes) < 2:
        return None, None

    # Sort by text length: shortest = title, longest = lyrics
    text_shapes_sorted = sorted(text_shapes,
                                key=lambda s: len(s.text_frame.text))
    title_shape = text_shapes_sorted[0]
    lyrics_shape = text_shapes_sorted[-1]

    title_text = title_shape.text_frame.text.strip()
    # Strip whitespace-only lines (empty paragraphs from the source PPT)
    lyrics_lines = [l for l in lyrics_shape.text_frame.text.split('\n') if l.strip()]
    lyrics_text = '\n'.join(lyrics_lines)

    # Title must either carry a page number (N/M) for multi-page songs,
    # or be short enough to be a song name (single-page songs have no number).
    has_page_num = bool(re.search(r'\d+/\d+', title_text))
    if not has_page_num and len(title_text) > 40:
        return None, None

    if not lyrics_text:
        return None, None

    return title_text, lyrics_text
