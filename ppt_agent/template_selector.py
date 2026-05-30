"""Select the correct PPT template based on worship date (Requirement 11)."""

import os
from datetime import date


def select_template(has_communion, sunday_date, template_dir):
    """
    Template selection rules (Requirement 11):

    1. Christmas season (Dec 11–25): use the template whose filename date is
       closest to Dec 25 of that year (typically the late-December template).
    2. First Sunday of the month: use an 'AC' template.
       - If has_communion: pick the AC template with the most slides.
       - Otherwise: pick the most recent AC template.
    3. All other Sundays: use a non-AC, non-Christmas template (most recent).
    """
    templates = _list_templates(template_dir)
    if not templates:
        raise FileNotFoundError(f"No .pptx templates found in {template_dir}")

    month, day = sunday_date.month, sunday_date.day

    # ── Rule 1: Christmas season ──────────────────────────────────────────────
    # 1–2 Sundays immediately before/on Christmas Day (Dec 25): Dec 11–25
    is_christmas_season = (month == 12 and 11 <= day <= 25)
    if is_christmas_season:
        xmas_candidates = [t for t in templates if _is_christmas(t)]
        if xmas_candidates:
            # Pick the one whose filename date is closest to Dec 25
            christmas_day = date(sunday_date.year, 12, 25)
            return min(xmas_candidates,
                       key=lambda t: abs((_filename_date(t) - christmas_day).days))

    # ── Rule 2: First Sunday of the month → AC template ──────────────────────
    if _is_first_sunday(sunday_date):
        ac_templates = [t for t in templates if _is_ac(t)]
        if ac_templates:
            if has_communion:
                return max(ac_templates, key=_slide_count)
            return ac_templates[-1]   # most recent

    # ── Rule 3: Regular Sunday → non-AC, non-Christmas template ──────────────
    regular = [t for t in templates
               if not _is_ac(t) and not _is_christmas(t)]
    if regular:
        return regular[-1]   # most recent

    return templates[-1]   # absolute fallback


# ── Helpers ───────────────────────────────────────────────────────────────────

def _list_templates(template_dir):
    """Sorted list of full paths to .pptx files in template_dir."""
    return sorted(
        os.path.join(template_dir, f)
        for f in os.listdir(template_dir)
        if f.endswith('.pptx')
    )


def _is_ac(path):
    name = os.path.basename(path)
    return '- AC -' in name or '-AC-' in name


def _is_christmas(path):
    name = os.path.basename(path)
    return any(kw in name for kw in ('星辰', '聖誕', 'Christmas'))


def _is_first_sunday(d):
    """True if d (a Sunday, weekday==6) is the first Sunday of its month."""
    return d.day <= 7


def _filename_date(path):
    """Extract the date embedded at the start of the template filename."""
    import re
    from datetime import datetime
    m = re.match(r'^(\d{8})', os.path.basename(path))
    if m:
        try:
            return datetime.strptime(m.group(1), '%Y%m%d').date()
        except ValueError:
            pass
    return date.min


def _slide_count(path):
    from pptx import Presentation
    try:
        return len(Presentation(path).slides)
    except Exception:
        return 0
