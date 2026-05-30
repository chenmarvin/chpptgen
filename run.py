#!/usr/bin/env python3
"""
客語堂敬拜PPT生成器
Run: python3 run.py
"""

import os
import sys

# Allow running from project root
sys.path.insert(0, os.path.dirname(__file__))

from ppt_agent.config import CHURCH_PPT_DIR, HAKKA_BIBLE_DIR, PPT_STORAGE_DIR, TEMPLATE_DIR
from ppt_agent.docx_parser import find_closest_sunday_doc, parse_weekly_doc
from ppt_agent.song_finder import find_song_in_library
from ppt_agent.bible_finder import extract_bible_verses, chunk_verses_for_slides
from ppt_agent.template_selector import select_template
from ppt_agent.ppt_builder import build_ppt


def main():
    print("=" * 55)
    print("  客語堂敬拜PPT生成器")
    print("=" * 55)

    # ── Step 1 & 2: Find the closest Sunday's 週報 docx ─────────────────────
    docx_path, sunday = find_closest_sunday_doc(PPT_STORAGE_DIR)
    if not docx_path:
        print(f"\n❌ 找不到任何週報文件 (格式: YYYYMMDD恩霖堂週報.docx)")
        print(f"   搜尋目錄: {PPT_STORAGE_DIR}")
        sys.exit(1)
    print(f"\n本主日日期: {sunday.strftime('%Y年%m月%d日')}")
    print(f"✓ 週報文件: {os.path.basename(docx_path)}")

    # ── Step 3: Parse the announcement ───────────────────────────────────────
    print("\n解析週報...")
    try:
        worship = parse_weekly_doc(docx_path)
    except Exception as e:
        print(f"❌ 解析週報失敗: {e}")
        sys.exit(1)

    print(f"  詩歌     : {', '.join(worship['songs']) or '(未找到)'}")
    print(f"  經文     : {worship['bible_ref_str'] or '(未找到)'}")
    print(f"  講題     : {worship['sermon_topic'] or '(未找到)'}")
    print(f"  使徒信經 : {'是' if worship['has_apostles_creed'] else '否'}")
    print(f"  聖餐     : {'是' if worship['has_communion'] else '否'}")
    print(f"  講員     : {worship['speaker'] or '(未找到)'}")

    if not worship['songs']:
        print("\n❌ 無法從週報中解析詩歌名稱，請檢查週報格式。")
        sys.exit(1)

    # ── Step 4: Find song lyrics from PPT library ─────────────────────────────
    print("\n搜尋詩歌歌詞...")
    songs_data = []
    for song_name in worship['songs']:
        verses = find_song_in_library(song_name, CHURCH_PPT_DIR)
        if verses:
            print(f"  ✓ {song_name}: 找到 {len(verses)} 張投影片")
        else:
            print(f"  ⚠ {song_name}: 找不到歌詞，使用預留位置")
            verses = [{'title': f'{song_name}', 'lyrics': '(歌詞未找到，請手動輸入)'}]
        songs_data.append({'name': song_name, 'verses': verses})

    # ── Step 5: Extract Bible verses ─────────────────────────────────────────
    print("\n提取聖經經文...")
    bible_slides = []
    if worship['bible_refs']:
        try:
            for ref in worship['bible_refs']:
                verses = extract_bible_verses(ref, HAKKA_BIBLE_DIR)
                chunks = chunk_verses_for_slides(verses, ref)
                bible_slides.extend(chunks)
            print(f"  ✓ {worship['bible_ref_str']}: 分成 {len(bible_slides)} 張投影片")
        except Exception as e:
            print(f"  ⚠ 提取經文失敗: {e}")
            bible_slides = [{'header': worship['bible_ref_str'], 'text': '(經文未找到，請手動輸入)'}]
    else:
        print("  ⚠ 無法解析經文引用")
        bible_slides = [{'header': '', 'text': '(請手動輸入經文)'}]

    # ── Step 6: Select template ───────────────────────────────────────────────
    print("\n選擇模板...")
    try:
        template_path = select_template(
            worship['has_communion'],
            sunday,
            TEMPLATE_DIR,
        )
        print(f"  ✓ {os.path.basename(template_path)}")
    except Exception as e:
        print(f"❌ 選擇模板失敗: {e}")
        sys.exit(1)

    # ── Step 7: Build the PPT ────────────────────────────────────────────────
    output_filename = f"{sunday.strftime('%Y%m%d')} - {' '.join(worship['songs'])}.pptx"
    output_path = os.path.join(PPT_STORAGE_DIR, output_filename)

    print(f"\n生成PPT...")
    try:
        build_ppt(
            template_path=template_path,
            date_str=sunday.strftime('%Y.%m.%d'),
            songs_data=songs_data,
            bible_slides=bible_slides,
            sermon_topic=worship['sermon_topic'],
            bible_ref_str=worship['bible_ref_str'],
            speaker=worship['speaker'],
            output_path=output_path,
        )
    except Exception as e:
        import traceback
        print(f"❌ 生成PPT失敗: {e}")
        traceback.print_exc()
        sys.exit(1)

    print(f"\n{'=' * 55}")
    print(f"  ✓ PPT已生成!")
    print(f"  {output_path}")
    print(f"{'=' * 55}")


if __name__ == '__main__':
    main()
