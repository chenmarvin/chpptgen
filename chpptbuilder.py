#!/usr/bin/env python3
"""
客語堂敬拜PPT生成器 - GUI
Run: python3 gui.py
"""

import os
import re
import sys
import traceback
from datetime import date

sys.path.insert(0, os.path.dirname(__file__))

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QFont, QFontDatabase
from PySide6.QtGui import QKeySequence
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget,
    QVBoxLayout, QHBoxLayout, QFormLayout,
    QLabel, QLineEdit, QCheckBox, QTextEdit,
    QPushButton, QFileDialog, QGroupBox,
    QSizePolicy, QDialog, QDialogButtonBox,
    QMessageBox, QMenuBar, QSpinBox,
)

_PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
_ENV_FILE = os.path.join(_PROJECT_DIR, ".env")


def _load_env_file():
    """Load KEY=VALUE pairs from .env into os.environ (simple parser, no deps)."""
    if not os.path.exists(_ENV_FILE):
        return
    with open(_ENV_FILE, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, _, value = line.partition("=")
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = value


def _save_api_key(api_key: str):
    """Persist ANTHROPIC_API_KEY to .env file."""
    lines = []
    if os.path.exists(_ENV_FILE):
        with open(_ENV_FILE, encoding="utf-8") as f:
            lines = f.readlines()
    # Replace existing key line or append
    key_line = f'ANTHROPIC_API_KEY="{api_key}"\n'
    replaced = False
    for i, line in enumerate(lines):
        if line.strip().startswith("ANTHROPIC_API_KEY"):
            lines[i] = key_line
            replaced = True
            break
    if not replaced:
        lines.append(key_line)
    with open(_ENV_FILE, "w", encoding="utf-8") as f:
        f.writelines(lines)
    os.environ["ANTHROPIC_API_KEY"] = api_key


def _save_email_settings(smtp_host: str, smtp_port: str, sender: str,
                          password: str, recipients: str):
    """Persist email settings to .env file and update os.environ."""
    settings = {
        "EMAIL_SMTP_HOST": smtp_host,
        "EMAIL_SMTP_PORT": smtp_port,
        "EMAIL_SENDER": sender,
        "EMAIL_PASSWORD": password,
        "EMAIL_RECIPIENTS": recipients,
    }
    lines = []
    if os.path.exists(_ENV_FILE):
        with open(_ENV_FILE, encoding="utf-8") as f:
            lines = f.readlines()

    for key, value in settings.items():
        new_line = f'{key}="{value}"\n'
        replaced = False
        for i, line in enumerate(lines):
            if line.strip().startswith(key):
                lines[i] = new_line
                replaced = True
                break
        if not replaced:
            lines.append(new_line)
        os.environ[key] = value

    with open(_ENV_FILE, "w", encoding="utf-8") as f:
        f.writelines(lines)


_load_env_file()

from ppt_agent.config import CHURCH_PPT_DIR, HAKKA_BIBLE_DIR, PPT_STORAGE_DIR, TEMPLATE_DIR
from ppt_agent.docx_parser import find_closest_sunday_doc, parse_weekly_doc, parse_bible_reference
from ppt_agent.song_finder import find_song_in_library, list_all_songs
from ppt_agent.bible_finder import extract_bible_verses, chunk_verses_for_slides
from ppt_agent.template_selector import select_template
from ppt_agent.ppt_builder import build_ppt
from ppt_agent.email_sender import send_ppt_email


# ── API key dialog ────────────────────────────────────────────────────────────

class ApiKeyDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("設定 Anthropic API 金鑰")
        self.setMinimumWidth(460)

        v = QVBoxLayout(self)

        info = QLabel(
            "AI 推薦詩歌功能需要 Anthropic API 金鑰。\n"
            "請至 console.anthropic.com 取得金鑰後貼入下方。\n"
            "金鑰將儲存於專案目錄的 .env 檔案中。"
        )
        info.setWordWrap(True)
        v.addWidget(info)

        form = QFormLayout()
        self.key_edit = QLineEdit()
        self.key_edit.setPlaceholderText("sk-ant-...")
        self.key_edit.setEchoMode(QLineEdit.Password)
        form.addRow("API 金鑰:", self.key_edit)
        v.addLayout(form)

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(self._accept)
        btns.rejected.connect(self.reject)
        v.addWidget(btns)

    def _accept(self):
        key = self.key_edit.text().strip()
        if not key:
            QMessageBox.warning(self, "錯誤", "請輸入 API 金鑰")
            return
        _save_api_key(key)
        self.accept()


# ── Email settings dialog ─────────────────────────────────────────────────────

class EmailSettingsDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("電子郵件設定")
        self.setMinimumWidth(500)

        v = QVBoxLayout(self)

        info = QLabel(
            "設定寄送PPT所需的郵件伺服器資訊。\n"
            "Gmail 用戶請使用「應用程式密碼」(App Password)，\n"
            "並確認已開啟兩步驟驗證。\n"
            "收件人可填入多個信箱，以逗號分隔。"
        )
        info.setWordWrap(True)
        v.addWidget(info)

        form = QFormLayout()
        form.setHorizontalSpacing(12)

        self.host_edit = QLineEdit(os.environ.get("EMAIL_SMTP_HOST", "smtp.gmail.com"))
        form.addRow("SMTP 伺服器:", self.host_edit)

        self.port_edit = QLineEdit(os.environ.get("EMAIL_SMTP_PORT", "587"))
        form.addRow("SMTP 埠:", self.port_edit)

        self.sender_edit = QLineEdit(os.environ.get("EMAIL_SENDER", ""))
        self.sender_edit.setPlaceholderText("your@gmail.com")
        form.addRow("寄件人信箱:", self.sender_edit)

        self.password_edit = QLineEdit(os.environ.get("EMAIL_PASSWORD", ""))
        self.password_edit.setEchoMode(QLineEdit.Password)
        self.password_edit.setPlaceholderText("應用程式密碼")
        form.addRow("SMTP 密碼:", self.password_edit)

        self.recipients_edit = QLineEdit(os.environ.get("EMAIL_RECIPIENTS", ""))
        self.recipients_edit.setPlaceholderText("a@example.com, b@example.com")
        form.addRow("收件人:", self.recipients_edit)

        v.addLayout(form)

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(self._accept)
        btns.rejected.connect(self.reject)
        v.addWidget(btns)

    def _accept(self):
        host = self.host_edit.text().strip()
        port = self.port_edit.text().strip()
        sender = self.sender_edit.text().strip()
        password = self.password_edit.text().strip()
        recipients = self.recipients_edit.text().strip()

        if not host or not port or not sender or not password or not recipients:
            QMessageBox.warning(self, "欄位不完整", "請填寫所有欄位")
            return
        if not port.isdigit():
            QMessageBox.warning(self, "格式錯誤", "SMTP 埠必須為數字")
            return

        _save_email_settings(host, port, sender, password, recipients)
        self.accept()


# ── Worker threads ────────────────────────────────────────────────────────────

class ParseThread(QThread):
    log = Signal(str)
    finished = Signal(bool, dict)  # success, worship dict

    def __init__(self, docx_path):
        super().__init__()
        self.docx_path = docx_path

    def run(self):
        try:
            self.log.emit(f"解析週報: {os.path.basename(self.docx_path)} ...")
            worship = parse_weekly_doc(self.docx_path)
            self.log.emit(f"  ✓ 詩歌     : {', '.join(worship['songs']) or '(未找到)'}")
            self.log.emit(f"  ✓ 經文     : {worship['bible_ref_str'] or '(未找到)'}")
            self.log.emit(f"  ✓ 講題     : {worship['sermon_topic'] or '(未找到)'}")
            self.log.emit(f"  ✓ 使徒信經 : {'是' if worship['has_apostles_creed'] else '否'}")
            self.log.emit(f"  ✓ 聖餐     : {'是' if worship['has_communion'] else '否'}")
            self.log.emit(f"  ✓ 講員     : {worship['speaker'] or '(未找到)'}")
            self.finished.emit(True, worship)
        except Exception as e:
            self.log.emit(f"❌ 解析失敗: {e}")
            self.log.emit(traceback.format_exc())
            self.finished.emit(False, {})


class GenerateThread(QThread):
    log = Signal(str)
    finished = Signal(bool, str)  # success, output_path or error message

    def __init__(self, songs, bible_ref_str, sermon_topic, speaker,
                 has_apostles_creed, has_communion, sunday,
                 song_similarity=0.70):
        super().__init__()
        self.songs = songs
        self.bible_ref_str = bible_ref_str
        self.sermon_topic = sermon_topic
        self.speaker = speaker
        self.has_apostles_creed = has_apostles_creed
        self.has_communion = has_communion
        self.sunday = sunday
        self.song_similarity = song_similarity

    def run(self):
        try:
            # ── Find song lyrics ──────────────────────────────────────────────
            self.log.emit("\n搜尋詩歌歌詞...")
            songs_data = []
            for song_name in self.songs:
                verses = find_song_in_library(song_name, CHURCH_PPT_DIR,
                                              log_cb=self.log.emit,
                                              threshold=self.song_similarity)
                if verses:
                    self.log.emit(f"  ✓ {song_name}: 找到 {len(verses)} 張投影片")
                else:
                    self.log.emit(f"  ⚠ {song_name}: 找不到歌詞，使用預留位置")
                    verses = [{'title': song_name, 'lyrics': '(歌詞未找到，請手動輸入)'}]
                songs_data.append({'name': song_name, 'verses': verses})

            # ── Extract Bible verses ──────────────────────────────────────────
            self.log.emit("\n提取聖經經文...")
            bible_refs = parse_bible_reference(self.bible_ref_str)
            bible_slides = []
            if bible_refs:
                try:
                    for ref in bible_refs:
                        verses = extract_bible_verses(ref, HAKKA_BIBLE_DIR)
                        chunks = chunk_verses_for_slides(verses, ref)
                        bible_slides.extend(chunks)
                    self.log.emit(f"  ✓ {self.bible_ref_str}: 分成 {len(bible_slides)} 張投影片")
                except Exception as e:
                    self.log.emit(f"  ⚠ 提取經文失敗: {e}")
                    bible_slides = [{'header': self.bible_ref_str, 'text': '(經文未找到，請手動輸入)'}]
            else:
                self.log.emit("  ⚠ 無法解析經文引用")
                bible_slides = [{'header': '', 'text': '(請手動輸入經文)'}]

            # ── Select template ───────────────────────────────────────────────
            self.log.emit("\n選擇模板...")
            template_path = select_template(self.has_communion, self.sunday, TEMPLATE_DIR)
            self.log.emit(f"  ✓ {os.path.basename(template_path)}")

            # ── Build PPT ─────────────────────────────────────────────────────
            output_filename = (
                f"{self.sunday.strftime('%Y%m%d')} - "
                f"{' '.join(self.songs)}.pptx"
            )
            output_path = os.path.join(PPT_STORAGE_DIR, output_filename)
            self.log.emit(f"\n生成PPT → {output_path}")

            build_ppt(
                template_path=template_path,
                date_str=self.sunday.strftime('%Y.%m.%d'),
                songs_data=songs_data,
                bible_slides=bible_slides,
                sermon_topic=self.sermon_topic,
                bible_ref_str=self.bible_ref_str,
                speaker=self.speaker,
                output_path=output_path,
            )
            self.finished.emit(True, output_path)

        except Exception as e:
            self.log.emit(f"❌ 生成失敗: {e}")
            self.log.emit(traceback.format_exc())
            self.finished.emit(False, str(e))


class SongRecommendThread(QThread):
    log = Signal(str)
    finished = Signal(bool, list)  # success, list of {name, reason}

    def __init__(self, topic, library_dir):
        super().__init__()
        self.topic = topic
        self.library_dir = library_dir

    def run(self):
        import json
        import anthropic

        try:
            # ── Build song catalog ────────────────────────────────────────────
            self.log.emit("掃描詩歌庫...")
            songs = list_all_songs(self.library_dir, progress_cb=self.log.emit)
            if not songs:
                self.log.emit("❌ 詩歌庫為空，無法推薦")
                self.finished.emit(False, [])
                return

            # Build a compact catalog string: name + first ~80 chars of lyrics
            catalog_lines = []
            for s in songs:
                snippet = s['first_verse'].replace('\n', ' ')[:80]
                catalog_lines.append(f"- {s['name']}：{snippet}")
            catalog_str = "\n".join(catalog_lines)

            # ── Call Claude API ───────────────────────────────────────────────
            self.log.emit("呼叫 AI 推薦詩歌...")
            client = anthropic.Anthropic()
            prompt = (
                f"以下是教會詩歌庫中的詩歌列表（格式：詩歌名稱：第一段歌詞節錄）：\n\n"
                f"{catalog_str}\n\n"
                f"本週講道主題是：「{self.topic}」\n\n"
                f"請從以上詩歌庫中，選出兩首最適合配合本週講道主題的詩歌。"
                f"詩歌名稱必須與列表中完全相符。"
                f"請以 JSON 陣列回覆，格式如下，不要加任何其他文字：\n"
                f'[{{"name":"詩歌名稱","reason":"推薦原因（一句話）"}},'
                f'{{"name":"詩歌名稱","reason":"推薦原因（一句話）"}}]'
            )

            message = client.messages.create(
                model="claude-haiku-4-5-20251001",
                max_tokens=512,
                messages=[{"role": "user", "content": prompt}],
            )
            raw = message.content[0].text.strip()
            self.log.emit(f"  (原始回應: {raw[:120]}{'...' if len(raw)>120 else ''})")

            # Strip markdown code fences if present (```json ... ```)
            cleaned = re.sub(r'^```[a-z]*\s*', '', raw, flags=re.IGNORECASE)
            cleaned = re.sub(r'\s*```$', '', cleaned).strip()

            # Extract the JSON array in case there is surrounding prose
            m = re.search(r'\[.*\]', cleaned, re.DOTALL)
            if m:
                cleaned = m.group(0)

            suggestions = json.loads(cleaned)
            if not isinstance(suggestions, list) or len(suggestions) < 2:
                raise ValueError(f"Unexpected response format: {raw}")

            self.finished.emit(True, suggestions[:2])

        except Exception as e:
            self.log.emit(f"❌ 推薦失敗: {e}")
            self.log.emit(traceback.format_exc())
            self.finished.emit(False, [])


class EmailThread(QThread):
    log = Signal(str)
    finished = Signal(bool, str)  # success, message

    def __init__(self, ppt_path: str, sunday_str: str):
        super().__init__()
        self.ppt_path = ppt_path
        self.sunday_str = sunday_str

    def run(self):
        try:
            send_ppt_email(
                ppt_path=self.ppt_path,
                sunday_str=self.sunday_str,
                log_cb=self.log.emit,
            )
            self.finished.emit(True, "郵件已成功寄出")
        except Exception as e:
            self.log.emit(f"❌ 寄送失敗: {e}")
            self.log.emit(traceback.format_exc())
            self.finished.emit(False, str(e))


# ── Main window ───────────────────────────────────────────────────────────────

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("客語堂敬拜PPT生成器")
        self.setMinimumWidth(680)

        self.sunday: date | None = None
        self._worker = None  # keep reference to prevent GC
        self._suggested_songs: list = []
        self._font_size: int = QApplication.instance().font().pointSize()
        self._last_ppt_path: str | None = None
        self._auto_email: bool = False

        self._build_ui()
        self._auto_detect()

    # ── UI construction ───────────────────────────────────────────────────────

    def _build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        layout.setSpacing(10)
        layout.setContentsMargins(0, 0, 14, 14)

        layout.addWidget(self._build_menu())
        layout.addWidget(self._build_file_group())
        layout.addWidget(self._build_info_group())
        layout.addWidget(self._build_suggest_group())
        layout.addWidget(self._build_buttons())
        layout.addWidget(self._build_log_group())

        # Give remaining space to the log group
        layout.setStretch(layout.count() - 1, 1)

    def _build_menu(self):
        menubar = QMenuBar()   # standalone widget — added directly to layout
        menubar.setNativeMenuBar(False)
        menubar.setStyleSheet("""
            QMenuBar {
                background-color: #e8e8e8;
                border-bottom: 1px solid #b0b0b0;
                padding: 2px 4px;
            }
            QMenuBar::item {
                padding: 4px 12px;
                border-radius: 3px;
            }
            QMenuBar::item:selected {
                background-color: #c0c0c0;
            }
            QMenu {
                background-color: #f5f5f5;
                border: 1px solid #b0b0b0;
            }
            QMenu::item {
                padding: 4px 24px 4px 12px;
            }
            QMenu::item:selected {
                background-color: #c0d8f0;
            }
        """)

        font_menu = menubar.addMenu("字型")
        zoom_in = font_menu.addAction("放大字型")
        zoom_in.setShortcut(QKeySequence("Ctrl+="))
        zoom_in.triggered.connect(lambda: self._change_font_size(+1))
        zoom_out = font_menu.addAction("縮小字型")
        zoom_out.setShortcut(QKeySequence("Ctrl+-"))
        zoom_out.triggered.connect(lambda: self._change_font_size(-1))
        reset_font = font_menu.addAction("重設字型大小")
        reset_font.setShortcut(QKeySequence("Ctrl+0"))
        reset_font.triggered.connect(self._reset_font_size)

        settings_menu = menubar.addMenu("設定")
        email_settings_action = settings_menu.addAction("電子郵件設定...")
        email_settings_action.triggered.connect(self._open_email_settings)

        help_menu = menubar.addMenu("操作說明")
        guide_action = help_menu.addAction("使用步驟說明")
        guide_action.triggered.connect(self._show_help)

        return menubar

    def _change_font_size(self, delta: int):
        self._font_size = max(7, min(24, self._font_size + delta))
        app = QApplication.instance()
        f = app.font()
        f.setPointSize(self._font_size)
        app.setFont(f)

    def _reset_font_size(self):
        self._font_size = 13
        app = QApplication.instance()
        f = app.font()
        f.setPointSize(self._font_size)
        app.setFont(f)

    def _show_help(self):
        msg = QDialog(self)
        msg.setWindowTitle("使用步驟說明")
        msg.setMinimumWidth(520)
        v = QVBoxLayout(msg)

        steps = (
            "<h3>客語堂敬拜PPT生成步驟</h3>"
            "<ol>"
            "<li><b>開啟週報文件</b>：程式啟動時自動偵測最近的週報(.docx)；"
            "或按「瀏覽…」手動選取。</li>"
            "<li><b>解析週報</b>：按「解析週報」，系統自動抓取詩歌、經文、"
            "講題、講員、使徒信經及聖餐資訊。</li>"
            "<li><b>確認／修改資訊</b>：在「週報資訊」區域核對各欄位，"
            "如有誤可直接編輯。</li>"
            "<li><b>（選）AI推薦詩歌</b>：填入講題後按「依講題推薦」，"
            "AI會從詩歌庫推薦兩首最合適的詩歌，可按「選用」套用。</li>"
            "<li><b>生成PPT</b>：確認資訊無誤後按「生成 PPT」，"
            "系統自動：<ul>"
            "<li>以相似度搜尋詩歌歌詞（94%相似即視為符合）</li>"
            "<li>從客語聖經文字檔擷取經文</li>"
            "<li>依禮拜內容選擇合適模板</li>"
            "<li>組合並輸出PPT至「客語堂PPT」資料夾</li>"
            "</ul></li>"
            "<li><b>完成</b>：執行記錄顯示輸出路徑，PPT即可在Google Drive取用。</li>"
            "</ol>"
            "<p style='color:gray;font-size:9pt;'>"
            "若詩歌或經文未找到，PPT會插入預留位置，請手動補充內容。</p>"
        )

        lbl = QLabel(steps)
        lbl.setWordWrap(True)
        lbl.setTextFormat(Qt.RichText)
        v.addWidget(lbl)

        btns = QDialogButtonBox(QDialogButtonBox.Ok)
        btns.accepted.connect(msg.accept)
        v.addWidget(btns)
        msg.exec()

    def _build_file_group(self):
        group = QGroupBox("週報文件")
        h = QHBoxLayout(group)

        self.file_edit = QLineEdit()
        self.file_edit.setPlaceholderText("尚未選擇週報文件 ...")
        self.file_edit.setReadOnly(True)

        browse_btn = QPushButton("瀏覽...")
        browse_btn.setFixedWidth(72)
        browse_btn.clicked.connect(self._browse_file)

        h.addWidget(self.file_edit)
        h.addWidget(browse_btn)
        return group

    def _build_info_group(self):
        group = QGroupBox("週報資訊")
        form = QFormLayout(group)
        form.setLabelAlignment(Qt.AlignRight)
        form.setHorizontalSpacing(12)

        self.date_label = QLabel("—")
        form.addRow("本主日:", self.date_label)

        self.songs_edit = QLineEdit()
        self.songs_edit.setPlaceholderText("詩歌名稱，以逗號分隔")
        form.addRow("詩歌:", self.songs_edit)

        self.bible_edit = QLineEdit()
        self.bible_edit.setPlaceholderText("例: 約翰福音9:1-41")
        form.addRow("經文:", self.bible_edit)

        self.topic_edit = QLineEdit()
        form.addRow("講題:", self.topic_edit)

        self.speaker_edit = QLineEdit()
        form.addRow("講員:", self.speaker_edit)

        for field in (self.songs_edit, self.bible_edit,
                      self.topic_edit, self.speaker_edit):
            field.setInputMethodHints(Qt.ImhNone)
            field.setAttribute(Qt.WA_InputMethodEnabled, True)

        creed_row = QWidget()
        creed_h = QHBoxLayout(creed_row)
        creed_h.setContentsMargins(0, 0, 0, 0)
        self.creed_check = QCheckBox("使徒信經")
        self.communion_check = QCheckBox("聖餐")
        creed_h.addWidget(self.creed_check)
        creed_h.addWidget(self.communion_check)
        creed_h.addStretch()
        form.addRow("禮儀:", creed_row)

        return group

    def _build_suggest_group(self):
        group = QGroupBox("AI 推薦詩歌")
        v = QVBoxLayout(group)
        v.setSpacing(6)

        hint = QLabel("根據講題，從詩歌庫中推薦最合適的兩首詩歌。")
        hint.setWordWrap(True)
        v.addWidget(hint)

        # Recommend button row
        btn_row = QHBoxLayout()
        self.recommend_btn = QPushButton("依講題推薦")
        self.recommend_btn.setFixedHeight(30)
        self.recommend_btn.clicked.connect(self._suggest_songs)
        btn_row.addWidget(self.recommend_btn)
        btn_row.addStretch()
        v.addLayout(btn_row)

        # Results area (hidden until suggestions arrive)
        self.suggest_result_widget = QWidget()
        self.suggest_result_widget.setVisible(False)
        result_v = QVBoxLayout(self.suggest_result_widget)
        result_v.setContentsMargins(0, 4, 0, 0)
        result_v.setSpacing(4)

        # Two suggestion rows
        self.suggest_rows = []
        for i in range(2):
            row_widget = QWidget()
            row_h = QHBoxLayout(row_widget)
            row_h.setContentsMargins(0, 0, 0, 0)

            index_lbl = QLabel(f"推薦 {i+1}：")
            index_lbl.setFixedWidth(54)
            name_lbl = QLabel()
            name_lbl.setWordWrap(True)
            reason_lbl = QLabel()
            reason_lbl.setWordWrap(True)
            reason_lbl.setStyleSheet("color: gray; font-size: 9pt;")

            use_btn = QPushButton("選用")
            use_btn.setFixedWidth(52)
            use_btn.setFixedHeight(26)
            use_btn.clicked.connect(lambda checked, idx=i: self._use_suggestion(idx))

            col_v = QVBoxLayout()
            col_v.setSpacing(0)
            col_v.addWidget(name_lbl)
            col_v.addWidget(reason_lbl)

            row_h.addWidget(index_lbl)
            row_h.addLayout(col_v, stretch=1)
            row_h.addWidget(use_btn)
            result_v.addWidget(row_widget)

            self.suggest_rows.append({'name': name_lbl, 'reason': reason_lbl})

        # Apply-all button
        apply_row = QHBoxLayout()
        self.apply_all_btn = QPushButton("套用全部推薦")
        self.apply_all_btn.setFixedHeight(28)
        self.apply_all_btn.clicked.connect(self._apply_all_suggestions)
        apply_row.addStretch()
        apply_row.addWidget(self.apply_all_btn)
        result_v.addLayout(apply_row)

        v.addWidget(self.suggest_result_widget)
        return group

    def _build_buttons(self):
        row = QWidget()
        h = QHBoxLayout(row)
        h.setContentsMargins(0, 0, 0, 0)

        self.parse_btn = QPushButton("解析週報")
        self.parse_btn.setFixedHeight(34)
        self.parse_btn.clicked.connect(self._parse)

        sim_label = QLabel("詩歌相似度:")
        self.sim_spin = QSpinBox()
        self.sim_spin.setRange(50, 100)
        self.sim_spin.setSingleStep(5)
        self.sim_spin.setValue(70)
        self.sim_spin.setSuffix(" %")
        self.sim_spin.setFixedWidth(72)
        self.sim_spin.setToolTip("搜尋詩歌時的標題相似度門檻（預設 70%）")

        self.generate_btn = QPushButton("生成 PPT")
        self.generate_btn.setFixedHeight(34)
        self.generate_btn.setEnabled(False)
        self.generate_btn.clicked.connect(self._generate)

        self.email_btn = QPushButton("寄送 PPT")
        self.email_btn.setFixedHeight(34)
        self.email_btn.setEnabled(False)
        self.email_btn.setToolTip("將最後生成的PPT以電子郵件寄送給設定的收件人")
        self.email_btn.clicked.connect(self._send_email)

        self.one_click_btn = QPushButton("一鍵完成")
        self.one_click_btn.setFixedHeight(34)
        self.one_click_btn.setEnabled(False)
        self.one_click_btn.setToolTip("生成PPT並自動寄送電子郵件")
        self.one_click_btn.clicked.connect(self._one_click)

        h.addWidget(self.parse_btn)
        h.addStretch()
        h.addWidget(sim_label)
        h.addWidget(self.sim_spin)
        h.addSpacing(12)
        h.addWidget(self.generate_btn)
        h.addSpacing(8)
        h.addWidget(self.email_btn)
        h.addSpacing(8)
        h.addWidget(self.one_click_btn)
        return row

    def _build_log_group(self):
        group = QGroupBox("執行記錄")
        v = QVBoxLayout(group)

        self.log_edit = QTextEdit()
        self.log_edit.setReadOnly(True)
        self.log_edit.setMinimumHeight(180)
        self.log_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        font = QFont("Monospace", 11)
        font.setStyleHint(QFont.Monospace)
        self.log_edit.setFont(font)

        clear_btn = QPushButton("清除記錄")
        clear_btn.setFixedWidth(80)
        clear_btn.setToolTip("清除執行記錄")
        clear_btn.clicked.connect(self.log_edit.clear)

        top = QHBoxLayout()
        top.addStretch()
        top.addWidget(clear_btn)
        v.addLayout(top)
        v.addWidget(self.log_edit)
        return group

    # ── Auto-detect ───────────────────────────────────────────────────────────

    def _auto_detect(self):
        self._log("自動偵測最近的週報文件...")
        docx_path, sunday = find_closest_sunday_doc(PPT_STORAGE_DIR)
        if docx_path:
            self._log(f"✓ 找到: {os.path.basename(docx_path)}")
            self._set_docx(docx_path, sunday)
            self._parse()
        else:
            self._log(f"⚠ 在 {PPT_STORAGE_DIR} 找不到週報文件")

    # ── Slots ─────────────────────────────────────────────────────────────────

    def _browse_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "選擇週報文件",
            PPT_STORAGE_DIR,
            "Word 文件 (*.docx)",
        )
        if not path:
            return

        # Derive sunday date from filename
        import re
        from datetime import datetime
        m = re.match(r'^(\d{8})', os.path.basename(path))
        if m:
            try:
                sunday = datetime.strptime(m.group(1), '%Y%m%d').date()
            except ValueError:
                sunday = date.today()
        else:
            sunday = date.today()

        self._set_docx(path, sunday)
        self._parse()

    def _set_docx(self, path, sunday):
        self.sunday = sunday
        self.file_edit.setText(path)
        self.date_label.setText(sunday.strftime('%Y年%m月%d日'))
        self.generate_btn.setEnabled(False)

    def _parse(self):
        path = self.file_edit.text()
        if not path:
            self._log("⚠ 請先選擇週報文件")
            return

        self._set_busy(True)
        self._worker = ParseThread(path)
        self._worker.log.connect(self._log)
        self._worker.finished.connect(self._on_parse_done)
        self._worker.start()

    def _on_parse_done(self, success, worship):
        self._set_busy(False)
        if not success:
            return
        self.songs_edit.setText('、'.join(worship.get('songs', [])))
        self.bible_edit.setText(worship.get('bible_ref_str', ''))
        self.topic_edit.setText(worship.get('sermon_topic', ''))
        self.speaker_edit.setText(worship.get('speaker', ''))
        self.creed_check.setChecked(worship.get('has_apostles_creed', False))
        self.communion_check.setChecked(worship.get('has_communion', False))
        self.generate_btn.setEnabled(True)
        self.one_click_btn.setEnabled(True)
        self._log("─" * 40)
        self._log("✓ 解析完成，可點選「生成 PPT」繼續。")

    def _generate(self):
        if not self.sunday:
            self._log("⚠ 缺少主日日期")
            return

        songs_raw = self.songs_edit.text().strip()
        songs = [s.strip() for s in songs_raw.replace('，', ',').replace('、', ',').split(',') if s.strip()]
        if not songs:
            self._log("⚠ 請輸入至少一首詩歌")
            return

        self._set_busy(True)
        self._worker = GenerateThread(
            songs=songs,
            bible_ref_str=self.bible_edit.text().strip(),
            sermon_topic=self.topic_edit.text().strip(),
            speaker=self.speaker_edit.text().strip(),
            has_apostles_creed=self.creed_check.isChecked(),
            has_communion=self.communion_check.isChecked(),
            sunday=self.sunday,
            song_similarity=self.sim_spin.value() / 100,
        )
        self._worker.log.connect(self._log)
        self._worker.finished.connect(self._on_generate_done)
        self._worker.start()

    def _suggest_songs(self):
        topic = self.topic_edit.text().strip()
        if not topic:
            self._log("⚠ 請先填寫講題")
            return
        if not os.environ.get("ANTHROPIC_API_KEY"):
            dlg = ApiKeyDialog(self)
            if dlg.exec() != QDialog.Accepted:
                return
        self._set_busy(True)
        self.suggest_result_widget.setVisible(False)
        self._log(f"\n── AI 推薦詩歌（講題：{topic}）──")
        self._worker = SongRecommendThread(topic, CHURCH_PPT_DIR)
        self._worker.log.connect(self._log)
        self._worker.finished.connect(self._on_suggest_done)
        self._worker.start()

    def _on_suggest_done(self, success, suggestions):
        self._set_busy(False)
        if not success or not suggestions:
            return
        self._suggested_songs = suggestions
        for i, s in enumerate(suggestions[:2]):
            self.suggest_rows[i]['name'].setText(s.get('name', ''))
            self.suggest_rows[i]['reason'].setText(s.get('reason', ''))
            self._log(f"  推薦 {i+1}: {s.get('name','')} — {s.get('reason','')}")
        self.suggest_result_widget.setVisible(True)
        self._log("✓ 推薦完成")

    def _use_suggestion(self, idx):
        if idx >= len(self._suggested_songs):
            return
        name = self._suggested_songs[idx].get('name', '')
        current = self.songs_edit.text().strip()
        songs = [s.strip() for s in current.replace('，', ',').replace('、', ',').split(',') if s.strip()]
        if idx < len(songs):
            songs[idx] = name
        else:
            songs.append(name)
        self.songs_edit.setText('、'.join(songs))

    def _apply_all_suggestions(self):
        names = [s.get('name', '') for s in self._suggested_songs if s.get('name')]
        if names:
            self.songs_edit.setText('、'.join(names))

    def _on_generate_done(self, success, result):
        self._set_busy(False)
        self._log("─" * 40)
        if success:
            self._log(f"✓ PPT 已生成!")
            self._log(f"  {result}")
            self._last_ppt_path = result
            self.email_btn.setEnabled(True)
            if self._auto_email:
                self._auto_email = False
                self._send_email()
        else:
            self._auto_email = False
            self._log(f"❌ 生成失敗: {result}")

    def _one_click(self):
        # Ensure email settings are configured before starting the pipeline
        if not os.environ.get("EMAIL_SENDER"):
            dlg = EmailSettingsDialog(self)
            if dlg.exec() != QDialog.Accepted:
                return
        self._log("\n── 一鍵完成：生成PPT並寄送電子郵件 ──")
        self._auto_email = True
        self._generate()

    def _open_email_settings(self):
        dlg = EmailSettingsDialog(self)
        dlg.exec()

    def _send_email(self):
        if not self._last_ppt_path:
            self._log("⚠ 尚無已生成的PPT，請先生成PPT")
            return

        # Ensure email settings exist
        if not os.environ.get("EMAIL_SENDER"):
            dlg = EmailSettingsDialog(self)
            if dlg.exec() != QDialog.Accepted:
                return

        sunday_str = (
            self.sunday.strftime('%Y年%m月%d日') if self.sunday else
            os.path.basename(self._last_ppt_path)
        )
        self._set_busy(True)
        self._log(f"\n── 寄送 PPT 電子郵件 ──")
        self._worker = EmailThread(self._last_ppt_path, sunday_str)
        self._worker.log.connect(self._log)
        self._worker.finished.connect(self._on_email_done)
        self._worker.start()

    def _on_email_done(self, success, message):
        self._set_busy(False)
        self._log("─" * 40)
        if success:
            self._log(f"✓ {message}")
        else:
            self._log(f"❌ 寄送失敗: {message}")

    # ── Helpers ───────────────────────────────────────────────────────────────

    def _set_busy(self, busy: bool):
        self.parse_btn.setEnabled(not busy)
        self.generate_btn.setEnabled(not busy)
        self.recommend_btn.setEnabled(not busy)
        self.one_click_btn.setEnabled(not busy)
        # email_btn stays enabled after PPT generation; only disable during active work
        if busy:
            self.email_btn.setEnabled(False)
        else:
            self.email_btn.setEnabled(self._last_ppt_path is not None)

    def _log(self, msg: str):
        self.log_edit.append(msg)
        from PySide6.QtGui import QTextCursor
        self.log_edit.moveCursor(QTextCursor.MoveOperation.End)


# ── Entry point ───────────────────────────────────────────────────────────────

def _setup_input_method():
    """
    Configure fcitx for Chinese input. Must be called before QApplication.
    """
    import subprocess
    import shutil
    import time

    # Force X11 backend for Qt and fcitx5 — WSL2's Wayland (WSLg) denies
    # the zwp_input_method_v1 protocol, which crashes fcitx5 if WAYLAND_DISPLAY is set.
    os.environ.pop("WAYLAND_DISPLAY", None)
    os.environ["QT_QPA_PLATFORM"] = "xcb"
    os.environ["QT_IM_MODULE"] = "fcitx"
    os.environ["GTK_IM_MODULE"] = "fcitx"
    os.environ["XMODIFIERS"] = "@im=fcitx"

    # Start fcitx5 daemon if available and not running
    if shutil.which("fcitx5"):
        result = subprocess.run(["pgrep", "-x", "fcitx5"], capture_output=True)
        if result.returncode != 0:
            # Write a default profile if none exists
            cfg_dir = os.path.expanduser("~/.config/fcitx5")
            profile_path = os.path.join(cfg_dir, "profile")
            if not os.path.exists(profile_path):
                os.makedirs(cfg_dir, exist_ok=True)
                with open(profile_path, "w") as f:
                    f.write(
                        "[Groups/0]\nName=Default\nDefault Layout=us\nDefaultIM=chewing\n\n"
                        "[Groups/0/Items/0]\nName=keyboard-us\nConfigPath=\n\n"
                        "[Groups/0/Items/1]\nName=chewing\nConfigPath=\n\n"
                        "[Groups/0/Items/2]\nName=pinyin\nConfigPath=\n\n"
                        "[GroupOrder]\n0=Default\n"
                    )
            # Launch fcitx5 with WAYLAND_DISPLAY unset so it doesn't attempt
            # the Wayland input-method protocol (denied in WSLg/XWayland).
            env = {k: v for k, v in os.environ.items() if k != "WAYLAND_DISPLAY"}
            subprocess.Popen(
                ["fcitx5", "-d"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                env=env,
            )
            time.sleep(1.0)


def main():
    _setup_input_method()
    app = QApplication(sys.argv)
    # Prevent Qt from auto-appending the script filename (sys.argv[0]) to
    # window titles, which produces "客語堂敬拜PPT生成器 — gui" with a
    # Unicode em-dash that renders as a control character on some X11 WMs.
    app.setApplicationName("客語堂敬拜PPT生成器")
    app.setApplicationDisplayName("客語堂敬拜PPT生成器")
    app.setStyle("Fusion")

    # Load CJK font from Windows fonts (accessible in WSL2)
    _WINDOWS_FONTS = "/mnt/c/Windows/Fonts"
    _CJK_CANDIDATES = [
        ("NotoSansTC-VF.ttf", "Noto Sans TC"),
        ("msjh.ttc",          "Microsoft JhengHei"),
        ("msjhbd.ttc",        "Microsoft JhengHei"),
        ("mingliu.ttc",       "MingLiU"),
    ]
    loaded_family = None
    for fname, family in _CJK_CANDIDATES:
        path = os.path.join(_WINDOWS_FONTS, fname)
        if os.path.exists(path):
            fid = QFontDatabase.addApplicationFont(path)
            if fid >= 0:
                loaded_family = family
                break

    font = QFont(loaded_family or "sans-serif", 13)
    app.setFont(font)

    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
