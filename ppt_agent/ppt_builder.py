"""Build the new Hakka worship PPT from a template."""

import copy
import math
import re
from lxml import etree
from pptx import Presentation

NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

SECTION_MARKERS = {
    '以揚聲讚美': 'praise',
    '以領受真道': 'word',
    '以回應奉獻': 'offering',
    '以關懷相交': 'fellowship',
    '以領受祝福': 'blessing',
}


# ── Public entry point ────────────────────────────────────────────────────────

def build_ppt(template_path, date_str, songs_data, bible_slides,
              sermon_topic, bible_ref_str, speaker, output_path):
    """
    Build the new PPT and save to output_path.

    Strategy
    --------
    1. Add ALL extra slides to the end FIRST (safe file numbers, no conflicts).
    2. Compute the desired slide order as a list of current indices.
    3. Reorder the sldIdLst in one shot (surplus slides become orphaned — fine).
    4. Update text in the appropriate slides.
    """
    prs = Presentation(template_path)

    # ── Analyse template structure ────────────────────────────────────────────
    sections = _find_sections(prs)
    praise_idx   = sections.get('praise')
    word_idx     = sections.get('word')
    offering_idx = sections.get('offering')

    if praise_idx is None or word_idx is None or offering_idx is None:
        raise ValueError("Template is missing required section divider slides "
                         "(以揚聲讚美 / 以領受真道 / 以回應奉獻).")

    original_count   = len(prs.slides)          # e.g. 25
    sermon_info_idx  = word_idx + 1
    song_slice       = list(range(praise_idx + 1, word_idx))
    speaker_idx      = offering_idx - 1
    bible_slice      = list(range(sermon_info_idx + 1, speaker_idx))

    new_verses = [v for s in songs_data for v in s['verses']]

    print(f"  Template: {original_count} slides")
    print(f"  Praise@{praise_idx+1}  Word@{word_idx+1}  Offering@{offering_idx+1}")
    print(f"  Song slides: {[i+1 for i in song_slice]}")
    print(f"  Bible slides: {[i+1 for i in bible_slice]}")
    print(f"  Speaker slide: {speaker_idx+1}")

    # ── Step 1: Duplicate reference slides to create extras (safe numbers) ───
    ref_song  = song_slice[0]  if song_slice  else None
    ref_bible = bible_slice[0] if bible_slice else None

    n_extra_song  = max(0, len(new_verses)    - len(song_slice))
    n_extra_bible = max(0, len(bible_slides)  - len(bible_slice))

    extra_song_idxs  = [_duplicate_slide(prs, ref_song)  for _ in range(n_extra_song)]
    extra_bible_idxs = [_duplicate_slide(prs, ref_bible) for _ in range(n_extra_bible)]
    # prs now has original_count + n_extra_song + n_extra_bible slides

    # ── Step 2: Build the desired slide order ─────────────────────────────────
    final_order = []

    # Before praise: date (0) + creed/intro slides (1..praise_idx)
    final_order.extend(range(praise_idx + 1))           # indices 0..praise_idx

    # Song slides
    for j in range(len(new_verses)):
        final_order.append(
            song_slice[j] if j < len(song_slice)
            else extra_song_idxs[j - len(song_slice)]
        )

    # 以領受真道 divider
    final_order.append(word_idx)

    # Sermon info
    final_order.append(sermon_info_idx)

    # Bible slides
    for j in range(len(bible_slides)):
        final_order.append(
            bible_slice[j] if j < len(bible_slice)
            else extra_bible_idxs[j - len(bible_slice)]
        )

    # Speaker slide
    final_order.append(speaker_idx)

    # Offering and beyond (offering_idx .. original_count-1)
    final_order.extend(range(offering_idx, original_count))

    # ── Step 3: Reorder the slide ID list ────────────────────────────────────
    xml_slides = prs.slides._sldIdLst
    all_ids    = list(xml_slides)

    # Remove all IDs and re-insert in desired order
    for sid in list(xml_slides):
        xml_slides.remove(sid)
    for idx in final_order:
        xml_slides.append(all_ids[idx])

    print(f"  Final slide count: {len(prs.slides)}")

    # ── Step 4: Update text in appropriate slides ─────────────────────────────
    # Positions in the reordered presentation:
    song_start   = praise_idx + 1
    sermon_pos   = song_start  + len(new_verses)  + 1   # +1 for 以領受真道
    bible_start  = sermon_pos  + 1
    speaker_pos  = bible_start + len(bible_slides)

    _update_date_slide(prs.slides[0], date_str)

    for j, verse in enumerate(new_verses):
        _update_song_slide(prs.slides[song_start + j], verse)

    _update_sermon_info_slide(prs.slides[sermon_pos], sermon_topic, bible_ref_str)

    for j, chunk in enumerate(bible_slides):
        _update_bible_slide(prs.slides[bible_start + j], chunk)

    _update_speaker_slide(prs.slides[speaker_pos], sermon_topic, speaker)

    # ── Enforce canonical content on fixed liturgical slides ──────────────────
    _fix_special_slides(prs)

    # ── Global post-processing (runs on all slides, including template slides) ─
    _post_process_all_slides(prs)

    # ── Save (remove any existing locked copy first) ──────────────────────────
    import os as _os
    if _os.path.exists(output_path):
        try:
            _os.remove(output_path)
        except PermissionError:
            # File may be open in PowerPoint / Google Drive — save alongside
            base, ext = _os.path.splitext(output_path)
            output_path = f"{base}_new{ext}"
            print(f"  ⚠ 原檔案被鎖定，改存為: {_os.path.basename(output_path)}")
    prs.save(output_path)


# ── Section detection ─────────────────────────────────────────────────────────

def _find_sections(prs):
    sections = {}
    for i, slide in enumerate(prs.slides):
        text = _all_text(slide)
        for marker, name in SECTION_MARKERS.items():
            if marker in text and name not in sections:
                sections[name] = i
    return sections


def _all_text(slide):
    return '\n'.join(
        shape.text_frame.text
        for shape in slide.shapes
        if shape.has_text_frame
    )


# ── Slide duplication ─────────────────────────────────────────────────────────

def _duplicate_slide(prs, src_idx):
    """
    Duplicate slide at src_idx, appending the copy at the end.
    Returns the new slide's index.
    """
    src = prs.slides[src_idx]
    new_slide = prs.slides.add_slide(src.slide_layout)

    # Clear auto-generated placeholder shapes
    sp_tree = new_slide.shapes._spTree
    for child in list(sp_tree):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in ('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp'):
            sp_tree.remove(child)

    # Copy relationships from source slide (preserves r:embed rIds used by pictures)
    for rId, rel in src.part.rels.items():
        if rId not in new_slide.part.rels:
            new_slide.part.rels._rels[rId] = rel

    # Copy all shapes from source
    for shape in src.shapes:
        sp_tree.append(copy.deepcopy(shape._element))

    return len(prs.slides) - 1


# ── Slide text updaters ───────────────────────────────────────────────────────

def _update_date_slide(slide, date_str):
    """Replace date text on the first slide."""
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text
        if re.search(r'\d{4}[.年]\d{1,2}', text):
            new_text = re.sub(r'\d{4}\.\d{2}\.\d{2}', date_str, text)
            if new_text != text:
                _set_tf_text(shape.text_frame, new_text)
                return
    # Fallback: first non-empty shape
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            _set_tf_text(shape.text_frame, date_str)
            return


def _update_sermon_info_slide(slide, sermon_topic, bible_ref_str):
    for shape in slide.shapes:
        if shape.has_text_frame and '證道主題' in shape.text_frame.text:
            _set_tf_text(shape.text_frame,
                         f"證道主題:\n{sermon_topic}\n\n經文：\n{bible_ref_str}")
            return


_DEFAULT_INS_EMU    = 45720   # default top/bottom internal text margin (EMU)
_DEFAULT_INS_LR_EMU = 91440   # default left/right internal text margin (EMU)
_MIN_LINE_SPC_PCT   = 80      # don't compress spacing below 80 % before shrinking font
_MAX_LINE_SPC_PCT   = 90      # cap line spacing at 90 % to leave bottom buffer


def _fit_lyrics_to_box(tf, shape):
    """
    Shrink font size so that:
      1. The longest lyric line fits on a single line (no word-wrap needed).
      2. All lines fit vertically within the text box height.
    Then set line spacing to distribute lines evenly in the available height.
    """
    NS = f'{{{NS_A}}}'
    txBody = tf._txBody

    # ── Available space inside the text box ──────────────────────────────────
    bodyPr = txBody.find(f'{NS}bodyPr')
    ins_t = int(bodyPr.get('insT', _DEFAULT_INS_EMU))    if bodyPr is not None else _DEFAULT_INS_EMU
    ins_b = int(bodyPr.get('insB', _DEFAULT_INS_EMU))    if bodyPr is not None else _DEFAULT_INS_EMU
    ins_l = int(bodyPr.get('insL', _DEFAULT_INS_LR_EMU)) if bodyPr is not None else _DEFAULT_INS_LR_EMU
    ins_r = int(bodyPr.get('insR', _DEFAULT_INS_LR_EMU)) if bodyPr is not None else _DEFAULT_INS_LR_EMU
    available_h = shape.height - ins_t - ins_b
    available_w = shape.width  - ins_l - ins_r
    if available_h <= 0 or available_w <= 0:
        return

    paras = txBody.findall(f'{NS}p')
    n_lines = max(1, len(paras))

    rPr_first = txBody.find(f'.//{NS}rPr')
    if rPr_first is None:
        return
    sz_hundredths = int(rPr_first.get('sz', '6000'))
    sz_emu = sz_hundredths * 12700 / 100      # hundredths-pt → EMU

    # ── Step 1: Shrink font so the longest line fits in available width ───────
    # Chinese characters are approximately square: char_width ≈ font_size (EMU)
    max_chars = max(
        (len(''.join(t.text or '' for t in p.iter(f'{NS}t'))) for p in paras),
        default=1
    )
    max_chars = max(1, max_chars)
    max_sz_for_width = available_w / max_chars
    sz_emu = min(sz_emu, max_sz_for_width)

    # ── Step 2: Shrink font so all lines fit vertically ───────────────────────
    # n_lines × sz_emu × (spc/100) = available_h  →  spc = available_h / (n_lines × sz_emu) × 100
    # Line spacing is capped at _MAX_LINE_SPC_PCT (90%) to leave a bottom buffer
    # and prevent the last line from being clipped by font descenders.
    required_spc = available_h / (n_lines * sz_emu) * 100
    if required_spc >= _MIN_LINE_SPC_PCT:
        line_spc_pct = min(_MAX_LINE_SPC_PCT, required_spc)
    else:
        line_spc_pct = _MIN_LINE_SPC_PCT
        sz_emu = min(sz_emu, available_h / (n_lines * (line_spc_pct / 100)))
        # Recalculate spacing with final font size
        required_spc = available_h / (n_lines * sz_emu) * 100
        line_spc_pct = min(_MAX_LINE_SPC_PCT, max(_MIN_LINE_SPC_PCT, required_spc))

    # ── Apply font size to all runs ───────────────────────────────────────────
    final_sz_hundredths = int(sz_emu / 12700 * 100)
    for rPr in txBody.findall(f'.//{NS}rPr'):
        rPr.set('sz', str(final_sz_hundredths))

    # ── Apply line spacing to every paragraph ────────────────────────────────
    spc_val = int(line_spc_pct * 1000)   # pptx unit: thousandths of a percent
    for para in paras:
        pPr = para.find(f'{NS}pPr')
        if pPr is None:
            pPr = etree.SubElement(para, f'{NS}pPr')
            para.insert(0, pPr)
        for old in pPr.findall(f'{NS}lnSpc'):
            pPr.remove(old)
        lnSpc  = etree.SubElement(pPr, f'{NS}lnSpc')
        spcPct = etree.SubElement(lnSpc, f'{NS}spcPct')
        spcPct.set('val', str(spc_val))


def _underline_text_frame(tf):
    """Add single underline to every run in a text frame."""
    for rPr in tf._txBody.findall(f'.//{{{NS_A}}}rPr'):
        rPr.set('u', 'sng')


# Canonical text for fixed liturgical slides that vary across templates.
# (x2) is kept inline on the last lyric line so _apply_repeat_marker_formatting
# renders it at half size attached to the line — not as an orphaned paragraph.
_SPECIAL_SLIDES = {
    '感恩奉獻詩歌': (
        '感謝感謝耶穌，感謝感謝耶穌\n'
        '感謝感謝耶穌在我心\n'
        '感謝感謝耶穌，感謝感謝耶穌\n'
        '感謝感謝耶穌在我心 (x2)'
    ),
    '願天阿爸賜福給你': (
        '願天阿爸賜福給你\n'
        '願天阿爸永遠保護你\n'
        '願天阿爸祂的面光照你\n'
        '願天阿爸賜你平安 (x2)'
    ),
}


def _fix_special_slides(prs):
    """
    Rewrite fixed liturgical slides to canonical content so all templates
    agree regardless of how the source PPTX was saved.

    Always rewrites — never skips based on content equality — because
    templates may store the same text across many runs with different rPr
    values or paragraph spacing (spcBef/spcFirstLastPara) that cause layout
    drift.  Rewriting via _set_tf_text produces one clean run per line with
    consistent spacing, which _apply_repeat_marker_formatting can then
    split reliably.
    """
    NS = f'{{{NS_A}}}'
    for slide in prs.slides:
        text_shapes = [s for s in slide.shapes
                       if s.has_text_frame and s.text_frame.text.strip()]
        for shape in text_shapes:
            title = shape.text_frame.text.strip()
            if title in _SPECIAL_SLIDES:
                # Lyrics shape = shape with the most text on this slide
                lyrics_shape = max(
                    text_shapes,
                    key=lambda s: len(s.text_frame.text)
                )
                if lyrics_shape is shape:
                    continue  # degenerate: title is the only shape
                canonical = _SPECIAL_SLIDES[title]
                _set_tf_text(lyrics_shape.text_frame, canonical)
                # Remove spcFirstLastPara so paragraph spacing is predictable
                bodyPr = lyrics_shape.text_frame._txBody.find(f'{NS}bodyPr')
                if bodyPr is not None:
                    bodyPr.attrib.pop('spcFirstLastPara', None)
                print(f"  [fix] {title}: rewrote lyrics to canonical form")
                break


def _post_process_all_slides(prs):
    """
    Global pass over every slide in the assembled PPT:
    1. Underline the title on song slides (short single-line shape + multi-line lyrics).
    2. Apply half-size formatting to repeat markers in every text box.
    Runs last so it covers both generated slides and unchanged template slides.
    """
    for slide in prs.slides:
        text_shapes = [s for s in slide.shapes
                       if s.has_text_frame and s.text_frame.text.strip()]
        if len(text_shapes) < 2:
            continue

        sorted_shapes = sorted(text_shapes, key=lambda s: len(s.text_frame.text))
        title_shape  = sorted_shapes[0]
        lyrics_shape = sorted_shapes[-1]

        title_text  = title_shape.text_frame.text.strip()
        lyrics_text = lyrics_shape.text_frame.text.strip()

        # Identify song slides: title is short & single-line, lyrics is multi-line.
        # Exclude Bible chapter headers like "出埃及記 4" (BookName + space + digits).
        is_song_slide = (
            '\n' not in title_text
            and len(title_text) <= 50
            and '\n' in lyrics_text
            and not re.match(r'.+\s+\d+$', title_text)
        )
        if is_song_slide:
            _underline_text_frame(title_shape.text_frame)

        # Apply repeat-marker half-sizing to every text shape (no-op if none found)
        for shape in text_shapes:
            _apply_repeat_marker_formatting(shape.text_frame)


_REPEAT_MARKER_RE = re.compile(
    r'^(.*?)\s*(\(x\s*\d+\)|x\s*\d+)\s*$', re.IGNORECASE
)


def _apply_repeat_marker_formatting(tf):
    """
    For any paragraph whose text ends with a repeat marker — (xN) or x N —
    split it into two runs: main text at the current font size, marker at half
    that size.  Also normalises 'x N' (with space) to 'xN'.
    Must be called AFTER _fit_lyrics_to_box so the base font size is already set.
    """
    NS_tag = f'{{{NS_A}}}'
    txBody  = tf._txBody

    for para in txBody.findall(f'{NS_tag}p'):
        text = ''.join(t.text or '' for t in para.iter(f'{NS_tag}t'))
        m = _REPEAT_MARKER_RE.match(text)
        if not m:
            continue

        main_text = m.group(1).rstrip()
        marker    = re.sub(r'(?i)x\s+(\d+)', r'x\1', m.group(2))  # x 2 → x2

        first_r  = para.find(f'{NS_tag}r')
        if first_r is None:
            continue
        rPr_tmpl = first_r.find(f'{NS_tag}rPr')
        full_sz  = int(rPr_tmpl.get('sz', '3600')) if rPr_tmpl is not None else 3600
        half_sz  = max(1, full_sz // 2)

        # Remove all existing runs and rebuild as two
        for r in para.findall(f'{NS_tag}r'):
            para.remove(r)

        r1 = etree.SubElement(para, f'{NS_tag}r')
        if rPr_tmpl is not None:
            r1.insert(0, copy.deepcopy(rPr_tmpl))
        t1 = etree.SubElement(r1, f'{NS_tag}t')
        t1.text = main_text + ' '

        r2 = etree.SubElement(para, f'{NS_tag}r')
        if rPr_tmpl is not None:
            rPr2 = copy.deepcopy(rPr_tmpl)
            rPr2.set('sz', str(half_sz))
            r2.insert(0, rPr2)
        t2 = etree.SubElement(r2, f'{NS_tag}t')
        t2.text = marker


def _set_title_text(tf, title_text):
    """
    Write song title text.  If title_text ends with a page number (N/M),
    that portion is rendered at half the font size of the main title.
    """
    NS = f'{{{NS_A}}}'
    m = re.match(r'^(.*?)(\d+/\d+)\s*$', title_text)
    if not m:
        _set_tf_text(tf, title_text)
        return

    song_name = m.group(1).rstrip()
    page_num  = m.group(2)

    # Write the full title first to inherit correct paragraph/run formatting
    _set_tf_text(tf, title_text)

    txBody = tf._txBody
    paras  = txBody.findall(f'{{{NS_A}}}p')
    if not paras:
        return
    para = paras[0]

    # Harvest existing rPr (set by _set_tf_text)
    existing_r = para.find(f'{{{NS_A}}}r')
    if existing_r is None:
        return
    rPr_tmpl = existing_r.find(f'{{{NS_A}}}rPr')

    # Remove all existing runs; we'll rebuild as two runs
    for r in para.findall(f'{{{NS_A}}}r'):
        para.remove(r)

    full_sz = int(rPr_tmpl.get('sz', '3600')) if rPr_tmpl is not None else 3600
    half_sz = max(1, full_sz // 2)

    # Run 1: song name at full size
    r1 = etree.SubElement(para, f'{{{NS_A}}}r')
    if rPr_tmpl is not None:
        r1.insert(0, copy.deepcopy(rPr_tmpl))
    t1 = etree.SubElement(r1, f'{{{NS_A}}}t')
    t1.text = song_name + ' '

    # Run 2: page number at half size
    r2 = etree.SubElement(para, f'{{{NS_A}}}r')
    if rPr_tmpl is not None:
        rPr2 = copy.deepcopy(rPr_tmpl)
        rPr2.set('sz', str(half_sz))
        r2.insert(0, rPr2)
    t2 = etree.SubElement(r2, f'{{{NS_A}}}t')
    t2.text = page_num


def _update_song_slide(slide, verse):
    """
    Update a song slide (title + lyrics).
    verse = {'title': str, 'lyrics': str}
    """
    # Exclude empty shapes from consideration
    text_shapes = [s for s in slide.shapes
                   if s.has_text_frame and s.text_frame.text.strip()]
    if not text_shapes:
        return

    # Shortest non-empty text → title;  longest → lyrics
    text_shapes_sorted = sorted(text_shapes, key=lambda s: len(s.text_frame.text))
    title_shape  = text_shapes_sorted[0]
    lyrics_shape = text_shapes_sorted[-1]

    _set_title_text(title_shape.text_frame, verse['title'])
    _set_tf_text(lyrics_shape.text_frame, verse['lyrics'])

    # normAutofit lets PowerPoint auto-shrink; _fit_lyrics_to_box does the
    # same calculation explicitly so other viewers (Google Slides, etc.) also
    # render within bounds.
    _set_autofit(title_shape.text_frame,  'norm')
    _set_autofit(lyrics_shape.text_frame, 'norm')
    lyrics_shape.text_frame.word_wrap = False
    _fit_lyrics_to_box(lyrics_shape.text_frame, lyrics_shape)
    # Apply half-size to any repeat markers AFTER fit (preserves the ratio)
    _apply_repeat_marker_formatting(lyrics_shape.text_frame)


def _apply_font_east_asian(tf, typeface):
    """Set East Asian font on every run in a text frame (needed for Hakka-specific glyphs)."""
    NS = f'{{{NS_A}}}'
    for rPr in tf._txBody.findall(f'.//{NS}rPr'):
        for ea in rPr.findall(f'{NS}ea'):
            rPr.remove(ea)
        ea = etree.Element(f'{NS}ea')
        ea.set('typeface', typeface)
        # Insert after <a:latin> if present, otherwise append
        latin_els = rPr.findall(f'{NS}latin')
        if latin_els:
            rPr.insert(list(rPr).index(latin_els[-1]) + 1, ea)
        else:
            rPr.append(ea)


def _update_bible_slide(slide, chunk):
    """
    Update a Bible verse slide.
    chunk = {'header': str, 'text': str}
    """
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            tf = shape.text_frame
            tf.word_wrap = True
            _set_tf_text(tf, f"{chunk['header']}\n{chunk['text']}")
            _apply_font_east_asian(tf, '細明體_HKSCS')
            # spAutoFit: box grows to fit content at full font size,
            # leaving the lower background visible — matches reference layout.
            _set_autofit(tf, 'sp')
            return


def _update_speaker_slide(slide, sermon_topic, speaker):
    """Update the sermon title + speaker slide."""
    text_shapes = [s for s in slide.shapes
                   if s.has_text_frame and s.text_frame.text.strip()]
    if len(text_shapes) >= 2:
        # Sort by vertical position: higher shape = topic, lower = speaker
        by_pos = sorted(text_shapes, key=lambda s: s.top)
        topic_shape   = by_pos[0]
        speaker_shape = by_pos[-1]
        _set_tf_text(topic_shape.text_frame,   sermon_topic)
        _set_tf_text(speaker_shape.text_frame, f" {speaker}")
        # Fix 3: resize topic shape to fit all lines, reposition speaker below
        _fix_speaker_spacing(topic_shape, speaker_shape)
    elif text_shapes:
        _set_tf_text(text_shapes[0].text_frame, f"{sermon_topic}\n\n{speaker}")


# ── Layout / formatting helpers ───────────────────────────────────────────────

def _set_autofit(tf, mode='no'):
    """
    Set the autofit mode on a text frame, clearing any baked-in fontScale.

    mode='no'   → <a:noAutofit/>   — text at natural size, clips if overflow
    mode='norm' → <a:normAutofit/> — shrinks font to fit the frame
    mode='sp'   → <a:spAutoFit/>   — expands shape to fit text

    Templates exported from Google Slides often embed a pre-calculated
    fontScale (e.g. fontScale="62500") that permanently shrinks text to
    62.5%.  Replacing the element clears that.
    """
    NS = f'{{{NS_A}}}'
    bodyPr = tf._txBody.find(f'{NS}bodyPr')
    if bodyPr is None:
        return
    for child in list(bodyPr):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in ('normAutofit', 'noAutofit', 'spAutoFit'):
            bodyPr.remove(child)
    tag_map = {'no': 'noAutofit', 'norm': 'normAutofit', 'sp': 'spAutoFit'}
    etree.SubElement(bodyPr, f'{NS}{tag_map[mode]}')


def _reset_autofit(tf):
    """Convenience wrapper: switch to noAutofit (used by song slides)."""
    _set_autofit(tf, 'no')


def _constrain_to_background(slide, text_shape, slide_w, slide_h):
    """
    Shrink text_shape so it fits within the largest picture on the slide
    (the background image).  Falls back to a 5 % slide-margin inset when
    no picture shape is present.
    """
    bg = None
    for shape in slide.shapes:
        if shape.shape_type == 13:          # MSO_SHAPE_TYPE.PICTURE
            if bg is None or shape.width * shape.height > bg.width * bg.height:
                bg = shape

    # 40 pt fixed margin — the background picture is full-slide so a
    # percentage-based margin is effectively zero; use a fixed value instead.
    MARGIN = int(40 * 12700)   # 40 pt → EMU

    if bg is not None:
        b_left, b_top     = bg.left + MARGIN,  bg.top + MARGIN
        b_right, b_bottom = bg.left + bg.width - MARGIN, bg.top + bg.height - MARGIN
    else:
        b_left, b_top, b_right, b_bottom = MARGIN, MARGIN, slide_w - MARGIN, slide_h - MARGIN

    new_left  = max(text_shape.left, b_left)
    new_top   = max(text_shape.top,  b_top)
    new_right  = min(text_shape.left + text_shape.width,  b_right)
    new_bottom = min(text_shape.top  + text_shape.height, b_bottom)

    if new_right > new_left and new_bottom > new_top:
        text_shape.left   = new_left
        text_shape.top    = new_top
        text_shape.width  = new_right  - new_left
        text_shape.height = new_bottom - new_top


def _fix_speaker_spacing(topic_shape, speaker_shape):
    """
    Resize the topic shape to fit its text lines, then position the
    speaker shape one blank line below — ensuring there is always a
    visible gap between sermon topic and speaker name.
    """
    NS = f'{{{NS_A}}}'
    txBody = topic_shape.text_frame._txBody

    # Derive line height from the first run's font size
    rPr = txBody.find(f'.//{NS}rPr')
    sz_hundredths = int(rPr.get('sz', '4800')) if rPr is not None else 4800
    sz_pt = sz_hundredths / 100
    line_height_emu = int(sz_pt * 1.2 * 12700)   # 1.2× line-spacing → EMU

    # Count non-empty paragraphs written into the topic shape
    paras = txBody.findall(f'{NS}p')
    n_lines = max(1, sum(
        1 for p in paras
        if ''.join(t.text or '' for t in p.iter(f'{NS}t')).strip()
    ))

    # Resize topic shape to exactly fit its content
    topic_shape.height = n_lines * line_height_emu

    # Place speaker shape one blank line below the topic shape
    speaker_shape.top = topic_shape.top + topic_shape.height + line_height_emu


# ── Low-level text-frame manipulation ────────────────────────────────────────

def _sanitize_xml(text):
    """
    Remove characters that are illegal in XML 1.0.
    Allowed: tab (0x09), LF (0x0A), CR (0x0D), 0x20-0xD7FF, 0xE000-0xFFFD.
    Strips NULL bytes, vertical-tab, form-feed, and other C0/C1 control chars.
    """
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]', '', text)


def _set_tf_text(tf, new_text):
    """
    Replace all text in a text frame, preserving the run/paragraph
    formatting extracted from the first non-empty paragraph.
    """
    txBody = tf._txBody
    paras  = txBody.findall(f'{{{NS_A}}}p')

    if not paras:
        tf.text = new_text
        return

    # Harvest formatting templates from the first paragraph with a run
    pPr_tmpl = None
    rPr_tmpl = None
    for p in paras:
        pPr = p.find(f'{{{NS_A}}}pPr')
        if pPr is not None and pPr_tmpl is None:
            pPr_tmpl = copy.deepcopy(pPr)
        r = p.find(f'{{{NS_A}}}r')
        if r is not None:
            rPr = r.find(f'{{{NS_A}}}rPr')
            if rPr is not None and rPr_tmpl is None:
                rPr_tmpl = copy.deepcopy(rPr)
        if pPr_tmpl is not None and rPr_tmpl is not None:
            break

    # Remove existing paragraphs
    for p in paras:
        txBody.remove(p)

    # Write new paragraphs — one per line
    for line in new_text.split('\n'):
        p = etree.SubElement(txBody, f'{{{NS_A}}}p')
        if pPr_tmpl is not None:
            p.insert(0, copy.deepcopy(pPr_tmpl))
        r = etree.SubElement(p, f'{{{NS_A}}}r')
        if rPr_tmpl is not None:
            r.insert(0, copy.deepcopy(rPr_tmpl))
        t = etree.SubElement(r, f'{{{NS_A}}}t')
        t.text = _sanitize_xml(line)
