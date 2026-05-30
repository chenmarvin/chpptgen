"""Parse the weekly 恩霖堂週報.docx to extract worship service information."""

import os
import re
from datetime import date, timedelta
from docx import Document


def find_closest_sunday_doc(directory, reference_date=None):
    """
    Scan directory for files matching '[YYYYMMDD]恩霖堂週報.docx' and return
    (full_path, sunday_date) for the one whose date is closest to reference_date.
    Returns (None, None) if no matching file is found.
    """
    from datetime import datetime

    if reference_date is None:
        reference_date = date.today()

    best = None  # (distance_days, file_date, full_path)
    for fname in os.listdir(directory):
        if '恩霖堂週報' not in fname or not fname.endswith('.docx'):
            continue
        m = re.match(r'^(\d{8})', fname)
        if not m:
            continue
        try:
            file_date = datetime.strptime(m.group(1), '%Y%m%d').date()
        except ValueError:
            continue
        # Only consider Sundays
        if file_date.weekday() != 6:
            continue
        dist = abs((file_date - reference_date).days)
        if best is None or dist < best[0]:
            best = (dist, file_date, os.path.join(directory, fname))

    if best is None:
        return None, None
    return best[2], best[1]


def parse_weekly_doc(docx_path):
    """
    Parse the 週報 docx and return a dict with:
      songs             – list of Hakka song names
      bible_refs        – list of (book, chapter, verse_start, verse_end) tuples
      bible_ref_str     – human-readable reference string (e.g. '約翰福音9:1-41')
      sermon_topic      – sermon title string
      has_apostles_creed – bool (Hakka rule: first Sunday of the month only)
      has_communion     – bool
      speaker           – speaker name from the service roster
    """
    from datetime import datetime

    doc = Document(docx_path)

    # ── Derive Sunday date from filename (YYYYMMDD prefix) ───────────────────
    fname = os.path.basename(docx_path)
    m = re.match(r'^(\d{8})', fname)
    sunday_date = datetime.strptime(m.group(1), '%Y%m%d').date() if m else None

    # Hakka 使徒信經 rule: recite on the first Sunday of the month (day 1–7).
    # This is independent of the Mandarin session's 週報 content.
    is_first_sunday = sunday_date is not None and sunday_date.day <= 7
    print(f"  [parse] 使徒信經 (Hakka rule): first Sunday of month = {is_first_sunday}"
          f"  (date={sunday_date}, day={sunday_date.day if sunday_date else '?'})")

    result = {
        'songs': [],
        'bible_refs': [],
        'bible_ref_str': '',
        'sermon_topic': '',
        'has_apostles_creed': is_first_sunday,
        'has_communion': False,
        'speaker': '',
    }

    # ── Worship schedule is in the FIRST table ───────────────────────────────
    if not doc.tables:
        raise ValueError("No tables found in the document.")

    schedule_table = doc.tables[0]
    for row_idx, row in enumerate(schedule_table.rows):
        cell_text = row.cells[0].text.strip()

        if '聖餐' in cell_text or '聖 餐' in cell_text:
            result['has_communion'] = True
            print(f"  [parse] 聖餐 found:   table[0] row[{row_idx}] → {cell_text[:60]!r}")

        # ── Songs ─────────────────────────────────────────────────────────────
        if '詩歌：(客)' in cell_text:
            # Format: "詩歌：(客) song1、song2\n      (國) ..."
            # Only 、is the song separator; ，may appear inside a song title.
            match = re.search(r'詩歌：\(客\)\s*(.+?)(?:\n|\(國\)|$)', cell_text, re.DOTALL)
            if match:
                songs_str = match.group(1).strip()
                songs = re.split(r'[、]', songs_str)
                result['songs'] = [s.strip() for s in songs if s.strip()]

        # ── Bible reference & sermon topic ────────────────────────────────────
        if '經 文' in cell_text and '講 題' in cell_text:
            # Two formats:
            #   Shared speaker:    經 文：(客) (國) 馬太福音28:1-10
            #   Separate speakers: 經 文：(客) 以弗所書1:23  (國) 出埃及記2:1-10
            # In both cases we want the Hakka (客) text.
            ref_match = re.search(
                r'經\s*文[：:][^\n]*?\(客\)\s*(.+?)(?=\s*\(國\)|\n|$)', cell_text)
            if ref_match:
                # Format 1: captured text may start with "(國) ..." — strip it
                ref_str = re.sub(r'^\(國\)\s*', '', ref_match.group(1)).strip()
                result['bible_ref_str'] = ref_str
                result['bible_refs'] = parse_bible_reference(ref_str)

            topic_match = re.search(
                r'講\s*題[：:][^\n]*?\(客\)\s*(.+?)(?=\s*\(國\)|\n|$)', cell_text)
            if topic_match:
                result['sermon_topic'] = re.sub(
                    r'^\(國\)\s*', '', topic_match.group(1)).strip()

    # ── Fallback: parse from paragraph text if table parsing missed anything ──
    if not result['sermon_topic'] or not result['bible_ref_str']:
        for para in doc.paragraphs:
            t = para.text.strip()
            if t.startswith('◆ 證道主題：') and not result['sermon_topic']:
                result['sermon_topic'] = t.replace('◆ 證道主題：', '').strip()
            if t.strip().startswith('經文：') and not result['bible_ref_str']:
                ref_str = t.replace('經文：', '').strip()
                result['bible_ref_str'] = ref_str
                result['bible_refs'] = parse_bible_reference(ref_str)

    # ── Speaker: look for 客語堂 講員 row in the service roster table ─────────
    result['speaker'] = _find_speaker(doc, schedule_table)

    return result


_SPEAKER_TITLES = ['牧師', '傳道師', '傳道', '教師', '長老', '執事']


def _find_speaker(doc, schedule_table):
    """Extract this Sunday's 客語堂 speaker (with title if found) from the doc."""
    sched_elem = schedule_table._tbl  # XML element — reliable identity check
    name = ''
    for tbl_idx, table in enumerate(doc.tables):
        if table._tbl is sched_elem:
            continue
        # Look for the service roster: needs at least 3 columns
        if len(table.columns) < 3:
            continue
        for row_idx, row in enumerate(table.rows):
            cells = [c.text.strip().replace('\n', '') for c in row.cells]
            if len(cells) < 3:
                continue
            col0 = cells[0]
            col1 = cells[1]
            col2 = cells[2]
            # Match: 客語堂 row + 講員 role + non-empty name in column 2
            if ('客' in col0 and '講' in col1
                    and col2
                    and not any(ch in col2 for ch in '客國語服事工/')):
                name = col2
                print(f"  [parse] 講員 found:   table[{tbl_idx}] row[{row_idx}] "
                      f"col0={col0!r} col1={col1!r} → name={name!r}")
                break
        if name:
            break

    if not name:
        return ''

    # Search each paragraph for "{name}{title}" to find the speaker's title
    for para_idx, para in enumerate(doc.paragraphs):
        for title in _SPEAKER_TITLES:
            if re.search(re.escape(name) + re.escape(title), para.text):
                full_name = name + ' ' + title
                print(f"  [parse] 講員職稱 found: para[{para_idx}] "
                      f"→ {para.text.strip()[:60]!r} → {full_name!r}")
                return full_name

    return name


_CHINESE_CHAPTER_CHARS = r'[一二三四五六七八九十百]+'


def _chinese_to_int(s):
    """Convert a Chinese numeral string (一 through 一百五十) to int."""
    digits = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5,
              '六': 6, '七': 7, '八': 8, '九': 9}
    s = s.strip()
    if not s:
        return 0
    if '百' in s:
        idx = s.index('百')
        hundreds = digits.get(s[:idx], 1) if idx > 0 else 1
        rest = _chinese_to_int(s[idx + 1:]) if idx + 1 < len(s) else 0
        return hundreds * 100 + rest
    if '十' in s:
        idx = s.index('十')
        tens = digits.get(s[:idx], 1) if idx > 0 else 1
        ones = digits.get(s[idx + 1:], 0) if idx + 1 < len(s) else 0
        return tens * 10 + ones
    return digits.get(s, 0)


def parse_bible_reference(ref_str):
    """
    Parse a Bible reference string into a list of
    (book, chapter, verse_start, verse_end) tuples.

    Handles:
      '約翰福音9:1-41'
      '馬可福音12:28-34'
      '約翰福音一章1-14節'      → Chinese chapter numeral + 章/節 delimiters
      '約翰福音1章1-14節'       → Arabic chapter + 章/節 delimiters
      '士師記 11-12'            → (book, 11, 1, 999, end_chapter=12)
      '詩篇84篇'                → whole chapter
    """
    refs = []
    # Split on semicolons or newlines for multiple passages
    for part in re.split(r'[;\n]', ref_str):
        part = part.strip()
        if not part:
            continue

        # Pattern: BookName ChineseChapter章VerseStart-VerseEnd節?
        m = re.match(
            r'^(.+?)(' + _CHINESE_CHAPTER_CHARS + r')章(\d+)\s*[-–~]\s*(\d+)節?$',
            part)
        if m:
            refs.append((m.group(1).strip(), _chinese_to_int(m.group(2)),
                         int(m.group(3)), int(m.group(4))))
            continue

        # Pattern: BookName ChineseChapter章SingleVerse節?
        m = re.match(
            r'^(.+?)(' + _CHINESE_CHAPTER_CHARS + r')章(\d+)節?$',
            part)
        if m:
            refs.append((m.group(1).strip(), _chinese_to_int(m.group(2)),
                         int(m.group(3)), int(m.group(3))))
            continue

        # Pattern: BookName ArabicChapter章VerseStart-VerseEnd節?
        m = re.match(r'^(.+?)(\d+)章(\d+)\s*[-–~]\s*(\d+)節?$', part)
        if m:
            refs.append((m.group(1).strip(), int(m.group(2)),
                         int(m.group(3)), int(m.group(4))))
            continue

        # Pattern: BookName ArabicChapter章SingleVerse節?
        m = re.match(r'^(.+?)(\d+)章(\d+)節?$', part)
        if m:
            refs.append((m.group(1).strip(), int(m.group(2)),
                         int(m.group(3)), int(m.group(3))))
            continue

        # Pattern: BookName Chapter:VerseStart-VerseEnd  (separator: - – ~)
        m = re.match(r'^(.+?)(\d+):(\d+)\s*[-–~]\s*(\d+)$', part)
        if m:
            refs.append((m.group(1).strip(), int(m.group(2)),
                         int(m.group(3)), int(m.group(4))))
            continue

        # Pattern: BookName Chapter:SingleVerse
        m = re.match(r'^(.+?)(\d+):(\d+)$', part)
        if m:
            refs.append((m.group(1).strip(), int(m.group(2)),
                         int(m.group(3)), int(m.group(3))))
            continue

        # Pattern: BookName ChapterStart-ChapterEnd (whole chapters)
        m = re.match(r'^(.+?)(\d+)\s*[-–]\s*(\d+)$', part)
        if m:
            refs.append((m.group(1).strip(), int(m.group(2)),
                         1, 999, int(m.group(3))))  # 999 = whole chapter
            continue

        # Pattern: BookName Chapter (whole chapter, e.g. 詩篇84篇)
        m = re.match(r'^(.+?)(\d+)篇?$', part)
        if m:
            refs.append((m.group(1).strip(), int(m.group(2)), 1, 999))
            continue

    return refs
