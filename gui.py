"""GUI定義（MainWindowクラス）"""

import os
from datetime import datetime

from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit,
    QFileDialog, QMessageBox, QListWidget, QListWidgetItem, QComboBox,
)
from PySide6.QtCore import Qt

from converter import convert_excel_to_md


class _DropListWidget(QListWidget):
    """ドラッグ＆ドロップ対応のQListWidget"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        paths = []
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith(".xlsx"):
                paths.append(path)
        if paths:
            self._add_paths(paths)
            event.acceptProposedAction()
        else:
            event.ignore()

    def _add_paths(self, paths: list[str]):
        """重複を除いてリストに追加する"""
        existing = {self.item(i).data(Qt.ItemDataRole.UserRole)
                    for i in range(self.count())}
        for path in paths:
            if path not in existing:
                item = QListWidgetItem(os.path.basename(path))
                item.setData(Qt.ItemDataRole.UserRole, path)
                item.setToolTip(path)
                self.addItem(item)
                existing.add(path)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self._output_paths: dict[str, str] = {}  # ファイル名 → フルパス
        self._build_ui()

    def _build_ui(self):
        self.setWindowTitle("Excel → Markdown 変換")
        self.resize(720, 700)
        self.setMinimumSize(600, 400)

        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)

        # --- 入力ファイル行 ---
        input_layout = QHBoxLayout()
        input_left = QVBoxLayout()
        input_left.addWidget(QLabel("入力ファイル"))
        self._file_list = _DropListWidget()
        input_left.addWidget(self._file_list)
        input_layout.addLayout(input_left, stretch=1)

        input_btns = QVBoxLayout()
        btn_add = QPushButton("追加...")
        btn_add.clicked.connect(self._on_add_files)
        input_btns.addWidget(btn_add)
        btn_remove = QPushButton("削除")
        btn_remove.clicked.connect(self._on_remove_file)
        input_btns.addWidget(btn_remove)
        btn_clear = QPushButton("クリア")
        btn_clear.clicked.connect(self._on_clear_files)
        input_btns.addWidget(btn_clear)
        input_btns.addStretch()
        input_layout.addLayout(input_btns)
        main_layout.addLayout(input_layout)

        # --- 出力先フォルダ行 ---
        output_row = QHBoxLayout()
        output_row.addWidget(QLabel("出力先フォルダ"))
        self._output_dir = QLineEdit()
        output_row.addWidget(self._output_dir)
        btn_browse_output = QPushButton("参照...")
        btn_browse_output.clicked.connect(self._on_browse_output)
        output_row.addWidget(btn_browse_output)
        main_layout.addLayout(output_row)

        # 注釈
        note = QLabel("※ 空欄の場合、各入力ファイルと同じフォルダに出力")
        note.setStyleSheet("color: gray;")
        note.setAlignment(Qt.AlignmentFlag.AlignCenter)
        main_layout.addWidget(note)

        # --- ボタン行 ---
        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self._btn_convert = QPushButton("変換")
        self._btn_convert.setFixedWidth(100)
        self._btn_convert.clicked.connect(self._on_convert)
        btn_row.addWidget(self._btn_convert)
        self._combo_output = QComboBox()
        self._combo_output.setMinimumWidth(200)
        self._combo_output.setEnabled(False)
        btn_row.addWidget(self._combo_output)
        self._btn_open = QPushButton("出力ファイルを開く")
        self._btn_open.clicked.connect(self._on_open_output)
        self._btn_open.setEnabled(False)
        btn_row.addWidget(self._btn_open)
        btn_row.addStretch()
        main_layout.addLayout(btn_row)

        # --- ログ欄 ---
        main_layout.addWidget(QLabel("ログ"))
        self._log_area = QTextEdit()
        self._log_area.setReadOnly(True)
        main_layout.addWidget(self._log_area, stretch=1)

    def _on_add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "入力ファイルを選択", "",
            "Excel Files (*.xlsx);;All Files (*)"
        )
        if paths:
            xlsx_paths = [p for p in paths if p.lower().endswith(".xlsx")]
            self._file_list._add_paths(xlsx_paths)

    def _on_remove_file(self):
        for item in self._file_list.selectedItems():
            self._file_list.takeItem(self._file_list.row(item))

    def _on_clear_files(self):
        self._file_list.clear()

    def _on_browse_output(self):
        folder = QFileDialog.getExistingDirectory(self, "出力先フォルダを選択")
        if folder:
            self._output_dir.setText(folder)

    def _on_convert(self):
        # 入力チェック
        if self._file_list.count() == 0:
            QMessageBox.warning(self, "エラー", "入力ファイルが追加されていません。")
            return

        output_dir = self._output_dir.text().strip()

        # 入力ファイルリストとその出力先パスを構築
        file_pairs = []  # [(input_path, output_path), ...]
        for i in range(self._file_list.count()):
            input_path = self._file_list.item(i).data(Qt.ItemDataRole.UserRole)
            base_name = os.path.splitext(os.path.basename(input_path))[0]
            if output_dir:
                out_path = os.path.join(output_dir, base_name + ".md")
            else:
                out_path = os.path.join(os.path.dirname(input_path), base_name + ".md")
            file_pairs.append((input_path, out_path))

        # 同名ファイル存在チェック
        existing = [out for _, out in file_pairs if os.path.exists(out)]
        if existing:
            names = "\n".join(os.path.basename(p) for p in existing)
            reply = QMessageBox.question(
                self, "上書き確認",
                f"以下のファイルは既に存在します。上書きしますか？\n\n{names}",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if reply == QMessageBox.StandardButton.No:
                self._log("変換中止: ユーザーによりキャンセル")
                return

        # UI状態変更
        self._btn_convert.setEnabled(False)
        self._combo_output.clear()
        self._combo_output.setEnabled(False)
        self._btn_open.setEnabled(False)
        self._output_paths.clear()

        success_count = 0
        total_count = len(file_pairs)

        for input_path, out_path in file_pairs:
            filename = os.path.basename(input_path)

            # ファイル存在チェック
            if not os.path.exists(input_path):
                self._log(f"エラー: ファイルが見つかりません - {input_path}")
                continue

            self._log(f"変換開始: {filename}")

            try:
                md_text = convert_excel_to_md(input_path, self._log)

                with open(out_path, "w", encoding="utf-8") as f:
                    f.write(md_text)

                self._log(f"変換完了: {out_path}")
                out_name = os.path.basename(out_path)
                self._output_paths[out_name] = out_path
                self._combo_output.addItem(out_name)
                success_count += 1

            except Exception as e:
                self._log(f"エラー: {filename} - {e}")

        self._log(f"全ファイル変換完了（{success_count}/{total_count} 成功）")

        # UI状態復帰
        if success_count > 0:
            self._combo_output.setEnabled(True)
            self._btn_open.setEnabled(True)
        self._btn_convert.setEnabled(True)

    def _on_open_output(self):
        name = self._combo_output.currentText()
        path = self._output_paths.get(name, "")
        if path and os.path.exists(path):
            os.startfile(path)

    def _log(self, message: str):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self._log_area.append(f"[{timestamp}] {message}")
