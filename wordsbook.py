import sys
import json
import os
import pandas as pd
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QMessageBox, QProgressBar,
    QFrame, QLineEdit
)
from PyQt5.QtCore import Qt, QRegExp
from PyQt5.QtGui import QFont, QKeySequence, QRegExpValidator
from PyQt5.QtWidgets import QShortcut

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "wordbook_progress.json")
BASE_FONT = "Arial"


def make_font(size, bold=True, italic=False):
    f = QFont(BASE_FONT, size)
    f.setBold(bold)
    f.setItalic(italic)
    # oblique 比 italic 倾斜角更小，更接近你要的效果
    if italic:
        f.setStyle(QFont.StyleOblique)
    return f


# ── 卡片 ─────────────────────────────────────────────────────────
class WordCard(QFrame):
    def __init__(self):
        super().__init__()
        self.setFrameShape(QFrame.StyledPanel)
        self.setStyleSheet("""
            QFrame {
                background: #ffffff;
                border-radius: 16px;
                border: 1px solid #e0e0e0;
            }
        """)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(40, 40, 40, 40)
        layout.setSpacing(14)

        self.num_label = QLabel("")
        self.num_label.setAlignment(Qt.AlignCenter)
        self.num_label.setFont(make_font(13, bold=True, italic=False))
        self.num_label.setStyleSheet("color: #aaa; border: none; background: transparent;")

        self.word_label = QLabel("")
        self.word_label.setAlignment(Qt.AlignCenter)
        self.word_label.setFont(make_font(52, bold=True, italic=True))
        self.word_label.setStyleSheet("color: #1a1a2e; border: none; background: transparent;")
        self.word_label.setWordWrap(True)

        self.phonetic_label = QLabel("")
        self.phonetic_label.setAlignment(Qt.AlignCenter)
        self.phonetic_label.setFont(make_font(20, bold=False, italic=True))
        self.phonetic_label.setStyleSheet("color: #4a90d9; border: none; background: transparent;")

        self.meaning_label = QLabel("")
        self.meaning_label.setAlignment(Qt.AlignCenter)
        self.meaning_label.setFont(make_font(18, bold=False, italic=True))
        self.meaning_label.setStyleSheet("color: #555; border: none; background: transparent;")
        self.meaning_label.setWordWrap(True)

        layout.addStretch()
        layout.addWidget(self.num_label)
        layout.addWidget(self.word_label)
        layout.addWidget(self.phonetic_label)
        layout.addWidget(self.meaning_label)
        layout.addStretch()

    def set_word(self, num, word, phonetic, meaning):
        self.num_label.setText(f"#{num}")
        self.word_label.setText(str(word)     if pd.notna(word)     else "")
        self.phonetic_label.setText(str(phonetic) if pd.notna(phonetic) else "")
        self.meaning_label.setText(str(meaning)  if pd.notna(meaning)  else "")


# ── 主窗口 ───────────────────────────────────────────────────────
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("单词本")
        self.setMinimumSize(720, 540)
        self.setAcceptDrops(True)

        self.words     = []
        self.notebook  = []
        self.index     = 0
        self.xlsx_path = ""

        self._build_ui()
        self._bind_shortcuts()

    # ── UI ───────────────────────────────────────────────────────
    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        central.setStyleSheet("background: #f0f2f5;")
        root = QVBoxLayout(central)
        root.setContentsMargins(24, 20, 24, 20)
        root.setSpacing(12)

        # 顶部
        top = QHBoxLayout()
        self.open_btn = QPushButton("📂 打开 xlsx")
        self.open_btn.clicked.connect(self.open_file_dialog)
        self.open_btn.setFixedHeight(36)
        self.open_btn.setStyleSheet(self._btn_style("#4a90d9"))

        self.export_btn = QPushButton("💾 导出单词本")
        self.export_btn.clicked.connect(self.export_notebook)
        self.export_btn.setFixedHeight(36)
        self.export_btn.setStyleSheet(self._btn_style("#27ae60"))
        self.export_btn.setEnabled(False)

        self.status_label = QLabel("请先打开 xlsx 文件（或拖入）")
        self.status_label.setFont(make_font(11, bold=True))
        self.status_label.setStyleSheet("color: #888;")

        top.addWidget(self.open_btn)
        top.addWidget(self.export_btn)
        top.addStretch()
        top.addWidget(self.status_label)
        root.addLayout(top)

        # 进度条
        self.progress = QProgressBar()
        self.progress.setFixedHeight(6)
        self.progress.setTextVisible(False)
        self.progress.setStyleSheet("""
            QProgressBar { border-radius: 3px; background: #dde; }
            QProgressBar::chunk { background: #4a90d9; border-radius: 3px; }
        """)
        root.addWidget(self.progress)

        # 卡片
        self.card = WordCard()
        root.addWidget(self.card, 1)

        # 跳转行
        jump_row = QHBoxLayout()
        jump_row.setSpacing(8)
        jump_label = QLabel("跳转到序号：")
        jump_label.setFont(make_font(12, bold=True))
        jump_label.setStyleSheet("color: #555;")

        self.jump_input = QLineEdit()
        self.jump_input.setFixedWidth(90)
        self.jump_input.setFixedHeight(32)
        self.jump_input.setAlignment(Qt.AlignCenter)
        self.jump_input.setFont(make_font(13, bold=True))
        self.jump_input.setPlaceholderText("序号")
        self.jump_input.setStyleSheet("""
            QLineEdit {
                border: 1.5px solid #4a90d9; border-radius: 6px;
                background: white; color: #1a1a2e;
            }
        """)
        self.jump_input.setValidator(QRegExpValidator(QRegExp(r"\d{1,5}"), self))
        self.jump_input.returnPressed.connect(self.jump_to_num)

        jump_btn = QPushButton("跳转")
        jump_btn.setFixedHeight(32)
        jump_btn.setFixedWidth(56)
        jump_btn.setFont(make_font(12, bold=True))
        jump_btn.clicked.connect(self.jump_to_num)
        jump_btn.setStyleSheet(self._btn_style("#4a90d9"))

        jump_row.addStretch()
        jump_row.addWidget(jump_label)
        jump_row.addWidget(self.jump_input)
        jump_row.addWidget(jump_btn)
        jump_row.addStretch()
        root.addLayout(jump_row)

        # 底部按钮
        bot = QHBoxLayout()
        bot.setSpacing(12)

        self.prev_btn = QPushButton("◀ 上一个  [←]")
        self.prev_btn.setFixedHeight(44)
        self.prev_btn.clicked.connect(self.prev_word)
        self.prev_btn.setStyleSheet(self._btn_style("#888"))
        self.prev_btn.setEnabled(False)

        self.star_btn = QPushButton("⭐ 加入单词本  [空格]")
        self.star_btn.setFixedHeight(44)
        self.star_btn.clicked.connect(self.toggle_star)
        self.star_btn.setStyleSheet(self._btn_style("#f39c12"))
        self.star_btn.setEnabled(False)

        self.next_btn = QPushButton("下一个  [→] ▶")
        self.next_btn.setFixedHeight(44)
        self.next_btn.clicked.connect(self.next_word)
        self.next_btn.setStyleSheet(self._btn_style("#4a90d9"))
        self.next_btn.setEnabled(False)

        bot.addWidget(self.prev_btn)
        bot.addWidget(self.star_btn, 1)
        bot.addWidget(self.next_btn)
        root.addLayout(bot)

        self.nb_label = QLabel("单词本：0 个")
        self.nb_label.setAlignment(Qt.AlignCenter)
        self.nb_label.setFont(make_font(11, bold=True))
        self.nb_label.setStyleSheet("color: #f39c12;")
        root.addWidget(self.nb_label)

    def _btn_style(self, color):
        return f"""
            QPushButton {{
                background: {color}; color: white;
                border-radius: 8px; font-size: 14px;
                font-weight: bold; border: none; padding: 0 18px;
            }}
            QPushButton:hover {{ background: #888888; }}
            QPushButton:disabled {{ background: #ccc; color: #fff; }}
        """

    def _update_star_btn(self, starred: bool):
        if starred:
            self.star_btn.setText("✅ 已在单词本  [空格]")
            self.star_btn.setStyleSheet(self._btn_style("#27ae60"))
        else:
            self.star_btn.setText("⭐ 加入单词本  [空格]")
            self.star_btn.setStyleSheet(self._btn_style("#f39c12"))

    # ── 快捷键 ───────────────────────────────────────────────────
    def _bind_shortcuts(self):
        QShortcut(QKeySequence(Qt.Key_Right), self, self.next_word)
        QShortcut(QKeySequence(Qt.Key_Left),  self, self.prev_word)
        QShortcut(QKeySequence(Qt.Key_Space), self, self.toggle_star)

    # ── 拖拽 ─────────────────────────────────────────────────────
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            url = event.mimeData().urls()[0].toLocalFile()
            if url.lower().endswith(('.xlsx', '.xls')):
                event.acceptProposedAction()
                return
        event.ignore()

    def dropEvent(self, event):
        path = event.mimeData().urls()[0].toLocalFile()
        self._load_file(path)

    # ── 文件加载 ─────────────────────────────────────────────────
    def open_file_dialog(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 xlsx 文件", "", "Excel (*.xlsx *.xls)")
        if path:
            self._load_file(path)

    def _load_file(self, path, restore_index=0, restore_notebook=None):
        try:
            df = pd.read_excel(path, header=0)
            if df.shape[1] < 4:
                QMessageBox.critical(self, "格式错误",
                    "文件列数不足 4 列，请确认是正确的单词表格式（序号/单词/注音/示意）。")
                return
            cols = [str(c).strip() for c in df.columns[:4]]
            expected = ["序号", "单词", "注音", "示意"]
            if cols != expected:
                reply = QMessageBox.question(
                    self, "格式警告",
                    f"检测到表头为：{cols}\n预期为：{expected}\n\n是否仍然按顺序强制加载？",
                    QMessageBox.Yes | QMessageBox.No)
                if reply != QMessageBox.Yes:
                    return
            df.columns = expected + list(df.columns[4:])

            self.words = [
                (row["序号"], row["单词"], row.get("注音", ""), row.get("示意", ""))
                for _, row in df.iterrows()
            ]
            self.notebook  = restore_notebook or []
            self.index     = min(restore_index, len(self.words) - 1)
            self.xlsx_path = path

            self.progress.setMaximum(max(len(self.words) - 1, 1))
            self._update_card()
            self._update_controls(True)
            self.status_label.setText(f"共 {len(self.words)} 个单词")
            self.nb_label.setText(f"单词本：{len(self.notebook)} 个")
            self.setWindowTitle(f"单词本 — {os.path.basename(path)}")
        except Exception as e:
            QMessageBox.critical(self, "错误", f"读取文件失败：{e}")

    # ── 卡片刷新 ─────────────────────────────────────────────────
    def _update_card(self):
        if not self.words:
            return
        num, word, phonetic, meaning = self.words[self.index]
        self.card.set_word(num, word, phonetic, meaning)
        self.progress.setValue(self.index)
        starred = any(w[1] == word for w in self.notebook)
        self._update_star_btn(starred)

    def _update_controls(self, enabled):
        self.prev_btn.setEnabled(enabled)
        self.next_btn.setEnabled(enabled)
        self.star_btn.setEnabled(enabled)
        self.export_btn.setEnabled(enabled)

    # ── 翻页 ─────────────────────────────────────────────────────
    def prev_word(self):
        if self.words and self.index > 0:
            self.index -= 1
            self._update_card()

    def next_word(self):
        if self.words and self.index < len(self.words) - 1:
            self.index += 1
            self._update_card()

    # ── 跳转 ─────────────────────────────────────────────────────
    def jump_to_num(self):
        if not self.words:
            return
        text = self.jump_input.text().strip()
        if not text:
            return
        try:
            target = int(text)
        except ValueError:
            QMessageBox.warning(self, "提示", "请输入有效的数字序号。")
            return
        nums = [w[0] for w in self.words]
        if target not in nums:
            QMessageBox.warning(self, "超出范围",
                f"序号 {target} 不存在，范围 {int(nums[0])}–{int(nums[-1])}。")
            self.jump_input.clear()
            return
        self.index = nums.index(target)
        self._update_card()
        self.jump_input.clear()

    # ── 收藏 ─────────────────────────────────────────────────────
    def toggle_star(self):
        if not self.words:
            return
        entry = self.words[self.index]
        word  = entry[1]
        if any(w[1] == word for w in self.notebook):
            self.notebook = [w for w in self.notebook if w[1] != word]
        else:
            self.notebook.append(entry)
        self.nb_label.setText(f"单词本：{len(self.notebook)} 个")
        self._update_card()

    # ── 导出 ─────────────────────────────────────────────────────
    def export_notebook(self):
        if not self.notebook:
            QMessageBox.information(self, "提示", "单词本是空的，请先加入单词！")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "导出单词本", "我的单词本.xlsx", "Excel (*.xlsx)")
        if not path:
            return
        try:
            import openpyxl
            from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
            from openpyxl import Workbook

            sorted_nb = sorted(self.notebook, key=lambda x: x[0])

            wb = Workbook()
            ws = wb.active
            ws.title = "单词本"

            header_fill = PatternFill("solid", fgColor="4A90D9")
            header_font = Font(name="Arial", bold=True, color="FFFFFF", size=12)
            center_align = Alignment(horizontal="center", vertical="center")
            thin   = Side(style="thin", color="CCCCCC")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            col_widths = [10, 20, 18, 32]
            for ci, w in enumerate(col_widths, 1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

            headers = ["序号", "单词", "注音", "示意"]
            for ci, col in enumerate(headers, 1):
                cell = ws.cell(row=1, column=ci, value=col)
                cell.font      = header_font
                cell.fill      = header_fill
                cell.alignment = center_align
                cell.border    = border

            for ri, entry in enumerate(sorted_nb, 2):
                for ci, val in enumerate(entry, 1):
                    cell = ws.cell(row=ri, column=ci, value=val)
                    cell.alignment = center_align
                    cell.border    = border
                    cell.font      = Font(name="Arial", size=11)

            ws.row_dimensions[1].height = 22
            wb.save(path)
            QMessageBox.information(self, "成功",
                f"已导出 {len(sorted_nb)} 个单词到：\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "错误", f"导出失败：{e}")

    # ── 进度存档 ─────────────────────────────────────────────────
    def _save_progress(self):
        if not self.xlsx_path:
            return
        data = {
            "xlsx_path": self.xlsx_path,
            "index":     self.index,
            "notebook":  [list(w) for w in self.notebook]
        }
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _load_progress(self):
        if not os.path.exists(CONFIG_PATH):
            return
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            path     = data.get("xlsx_path", "")
            idx      = data.get("index", 0)
            notebook = [tuple(w) for w in data.get("notebook", [])]
            if path and os.path.exists(path):
                self._load_file(path, restore_index=idx, restore_notebook=notebook)
        except Exception:
            pass

    # ── 关闭 ─────────────────────────────────────────────────────
    def closeEvent(self, event):
        if self.xlsx_path:
            reply = QMessageBox.question(
                self, "保存进度",
                "是否保存当前学习进度？\n（下次打开将自动恢复到当前位置，单词本也会保留）",
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel
            )
            if reply == QMessageBox.Cancel:
                event.ignore()
                return
            if reply == QMessageBox.Yes:
                self._save_progress()
        event.accept()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    win = MainWindow()
    win._load_progress()
    win.show()
    sys.exit(app.exec_())