# -*- coding: utf-8 -*-
"""Word / PPT / PDF 瘦身工具 - PySide6 界面入口。"""

from __future__ import annotations

import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor, QFont, QIcon
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.image_opt import PRESET_LABELS
from core.optimizer import OptimizeOptions, OptimizeResult, optimize_file, resolve_output_path

APP_VERSION = "1.1"
APP_AUTHOR = "libin"
SUPPORTED_DIALOG_FILTER = "Word/PPT/PDF 文档 (*.docx *.docm *.pptx *.pptm *.pdf)"
SUPPORTED_PATTERNS = ("*.docx", "*.docm", "*.pptx", "*.pptm", "*.pdf")
SUPPORTED_SUFFIXES = (".docx", ".docm", ".pptx", ".pptm", ".pdf")
LEGACY_SUFFIXES = (".doc", ".ppt")

COLOR_SUCCESS = QColor("#16A34A")
COLOR_ERROR = QColor("#DC2626")
COLOR_MUTED = QColor("#6B7280")

APP_QSS = """
QMainWindow { background: #F5F7FB; }
QWidget { font-family: "Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB"; font-size: 13px; color: #1F2937; }
QLabel#Title { font-size: 22px; font-weight: 700; color: #111827; }
QLabel#Subtitle { color: #6B7280; font-size: 12px; }
QFrame#DropZone { background: #FFFFFF; border: 2px dashed #CBD5E1; border-radius: 12px; }
QFrame#DropZone[dragActive="true"] { border-color: #2563EB; background: #EFF6FF; }
QLabel#DropTitle { font-size: 15px; font-weight: 600; color: #374151; }
QLabel#DropHint { color: #9CA3AF; font-size: 12px; }
QTableWidget { background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 10px; gridline-color: #F3F4F6; }
QHeaderView::section { background: #F9FAFB; border: none; border-bottom: 1px solid #E5E7EB; padding: 8px; font-weight: 600; }
QTableWidget::item { padding: 4px 6px; }
QTableWidget::item:selected { background: #DBEAFE; color: #1F2937; }
QPushButton { background: #FFFFFF; border: 1px solid #D1D5DB; border-radius: 8px; padding: 7px 14px; }
QPushButton:hover { background: #F3F4F6; }
QPushButton:disabled { color: #9CA3AF; background: #F9FAFB; }
QPushButton#Primary { background: #2563EB; color: #FFFFFF; border: none; padding: 9px 24px; font-weight: 600; }
QPushButton#Primary:hover { background: #1D4ED8; }
QPushButton#Primary:disabled { background: #BFDBFE; color: #EFF6FF; }
QComboBox { background: #FFFFFF; border: 1px solid #D1D5DB; border-radius: 6px; padding: 4px 10px; min-width: 120px; }
QComboBox:disabled { color: #9CA3AF; background: #F9FAFB; }
QLineEdit { background: #FFFFFF; border: 1px solid #D1D5DB; border-radius: 6px; padding: 5px 8px; }
QLineEdit:disabled { color: #9CA3AF; background: #F9FAFB; }
QCheckBox { spacing: 6px; }
QGroupBox { background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 10px; margin-top: 12px; padding: 14px 12px 12px 12px; font-weight: 600; }
QGroupBox::title { subcontrol-origin: margin; left: 12px; padding: 0 4px; color: #374151; }
QProgressBar { border: none; background: #E5E7EB; border-radius: 5px; height: 10px; text-align: center; }
QProgressBar::chunk { background: #2563EB; border-radius: 5px; }
QPlainTextEdit { background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 8px; padding: 6px; font-size: 12px; }
"""


def resource_path(rel: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def open_in_file_manager(path: str) -> None:
    """跨平台打开文件夹（Windows / macOS / Linux）。"""
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def format_size(num: int) -> str:
    if num < 1024:
        return "%d B" % num
    if num < 1024 * 1024:
        return "%.1f KB" % (num / 1024.0)
    return "%.2f MB" % (num / 1024.0 / 1024.0)


class FileTable(QTableWidget):
    delete_pressed = Signal()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Delete:
            self.delete_pressed.emit()
            return
        super().keyPressEvent(event)


class DropZone(QFrame):
    files_dropped = Signal(list)
    clicked = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAcceptDrops(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedHeight(96)

        layout = QVBoxLayout(self)
        layout.setSpacing(4)
        layout.setContentsMargins(16, 12, 16, 12)
        layout.setAlignment(Qt.AlignCenter)

        title = QLabel("＋  拖入 .docx / .pptx / .pdf 文件或文件夹")
        title.setObjectName("DropTitle")
        title.setAlignment(Qt.AlignCenter)
        hint = QLabel("也可以点击此处选择文件，支持批量处理")
        hint.setObjectName("DropHint")
        hint.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)
        layout.addWidget(hint)

    def _set_active(self, active: bool):
        self.setProperty("dragActive", active)
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self._set_active(True)
        else:
            event.ignore()

    def dragLeaveEvent(self, event):
        self._set_active(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        self._set_active(False)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            self.files_dropped.emit(paths)
            event.acceptProposedAction()

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.clicked.emit()
        super().mouseReleaseEvent(event)


class OptimizeWorker(QThread):
    progress = Signal(int)
    log = Signal(str)
    file_started = Signal(int)
    file_finished = Signal(int, object)
    all_finished = Signal(int, int, int, int)

    def __init__(self, jobs, options, out_dir, parent=None):
        super().__init__(parent)
        self.jobs = jobs
        self.options = options
        self.out_dir = out_dir

    def run(self):
        total = len(self.jobs)
        ok = 0
        failed = 0
        saved = 0
        for index, (row, path) in enumerate(self.jobs, 1):
            self.file_started.emit(row)
            src = Path(path)
            out_dir = Path(self.out_dir) if self.out_dir else None
            output_path = resolve_output_path(src, out_dir)
            self.log.emit("正在处理：%s" % src.name)
            result = optimize_file(src, output_path, self.options, self.log.emit)
            if result.success:
                ok += 1
                saved += result.saved_bytes
            else:
                failed += 1
            self.file_finished.emit(row, result)
            self.progress.emit(int(index * 100 / total) if total else 100)
        self.all_finished.emit(total, ok, failed, saved)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(
            "Word/PPT/PDF瘦身工具 v%s（作者：%s）" % (APP_VERSION, APP_AUTHOR)
        )
        self.resize(960, 720)
        self.setMinimumSize(780, 620)
        self.setAcceptDrops(True)

        icon_path = resource_path(os.path.join("assets", "icon.ico"))
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self.worker = None
        self._paths = set()

        self._build_ui()
        self._connect_signals()
        self._set_running(False)
        self._update_buttons()

    # ---------- UI ----------
    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(24, 20, 24, 18)
        root.setSpacing(12)

        title = QLabel("Word / PPT / PDF 瘦身工具")
        title.setObjectName("Title")
        subtitle = QLabel(
            "版本 %s · 作者 %s · 本地批量减小 .docx / .pptx / .pdf 体积 · 无损清理 + 可选图片压缩 · 不修改原文件"
            % (APP_VERSION, APP_AUTHOR)
        )
        subtitle.setObjectName("Subtitle")
        root.addWidget(title)
        root.addWidget(subtitle)

        self.drop_zone = DropZone()
        root.addWidget(self.drop_zone)

        self.table = FileTable(0, 4)
        self.table.setHorizontalHeaderLabels(["文件名", "原始大小", "处理结果", "状态"])
        self.table.verticalHeader().setVisible(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.verticalHeader().setDefaultSectionSize(32)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Stretch)
        header.setSectionResizeMode(1, QHeaderView.Fixed)
        header.setSectionResizeMode(2, QHeaderView.Fixed)
        header.setSectionResizeMode(3, QHeaderView.Fixed)
        self.table.setColumnWidth(1, 110)
        self.table.setColumnWidth(2, 110)
        self.table.setColumnWidth(3, 260)
        root.addWidget(self.table, 1)

        options_box = QGroupBox("瘦身选项")
        grid = QGridLayout(options_box)
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(10)

        self.chk_images = QCheckBox("压缩图片")
        self.chk_images.setChecked(True)
        self.combo_preset = QComboBox()
        for key in ("high", "balanced", "small"):
            self.combo_preset.addItem(PRESET_LABELS[key], key)
        self.combo_preset.setCurrentIndex(1)

        self.chk_clean = QCheckBox("清理隐藏冗余（缩略图 / 修订 ID / 未使用对象）")
        self.chk_clean.setChecked(True)

        self.radio_same = QRadioButton("原文件同级目录")
        self.radio_same.setChecked(True)
        self.radio_custom = QRadioButton("指定目录")
        self.out_group = QButtonGroup(self)
        self.out_group.addButton(self.radio_same)
        self.out_group.addButton(self.radio_custom)
        self.edit_out = QLineEdit()
        self.edit_out.setPlaceholderText("选择输出目录…")
        self.edit_out.setEnabled(False)
        self.btn_browse = QPushButton("浏览…")
        self.btn_browse.setEnabled(False)

        grid.addWidget(self.chk_images, 0, 0)
        grid.addWidget(QLabel("清晰度："), 0, 1)
        grid.addWidget(self.combo_preset, 0, 2)
        grid.addWidget(self.chk_clean, 1, 0, 1, 3)
        grid.addWidget(QLabel("输出位置："), 2, 0)
        out_row = QHBoxLayout()
        out_row.setSpacing(8)
        out_row.addWidget(self.radio_same)
        out_row.addWidget(self.radio_custom)
        out_row.addWidget(self.edit_out, 1)
        out_row.addWidget(self.btn_browse)
        grid.addLayout(out_row, 2, 1, 1, 4)
        grid.setColumnStretch(3, 1)
        root.addWidget(options_box)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.btn_add = QPushButton("添加文件")
        self.btn_add_folder = QPushButton("添加文件夹")
        self.btn_clear = QPushButton("清空列表")
        self.btn_open_out = QPushButton("打开输出目录")
        self.btn_start = QPushButton("开始瘦身")
        self.btn_start.setObjectName("Primary")
        btn_row.addWidget(self.btn_add)
        btn_row.addWidget(self.btn_add_folder)
        btn_row.addWidget(self.btn_clear)
        btn_row.addStretch(1)
        btn_row.addWidget(self.btn_open_out)
        btn_row.addWidget(self.btn_start)
        root.addLayout(btn_row)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(10)
        root.addWidget(self.progress)

        self.status_label = QLabel("请添加需要瘦身的 Word / PPT / PDF 文件")
        self.status_label.setObjectName("Subtitle")
        root.addWidget(self.status_label)

        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setFixedHeight(110)
        self.log_box.setMaximumBlockCount(500)
        root.addWidget(self.log_box)

    def _connect_signals(self):
        self.drop_zone.files_dropped.connect(self.add_paths)
        self.drop_zone.clicked.connect(self.pick_files)
        self.btn_add.clicked.connect(self.pick_files)
        self.btn_add_folder.clicked.connect(self.pick_folder)
        self.btn_clear.clicked.connect(self.clear_list)
        self.btn_start.clicked.connect(self.start_optimize)
        self.btn_open_out.clicked.connect(self.open_output_dir)
        self.btn_browse.clicked.connect(self.pick_output_dir)
        self.radio_custom.toggled.connect(self._on_output_mode_changed)
        self.table.delete_pressed.connect(self.delete_selected)
        self.table.cellDoubleClicked.connect(self._open_row_folder)
        self.table.itemSelectionChanged.connect(self._update_buttons)

    # ---------- 列表操作 ----------
    def pick_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "选择 Word / PPT / PDF 文件",
            "",
            SUPPORTED_DIALOG_FILTER,
        )
        if files:
            self.add_paths(files)

    def pick_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "选择包含文档的文件夹")
        if folder:
            self.add_paths([folder])

    def add_paths(self, paths):
        found = []
        for raw in paths:
            path = Path(raw)
            if path.is_dir():
                for pattern in SUPPORTED_PATTERNS:
                    found.extend(sorted(path.rglob(pattern)))
            elif path.suffix.lower() in SUPPORTED_SUFFIXES:
                found.append(path)
            elif path.suffix.lower() in LEGACY_SUFFIXES:
                self.log(
                    "不支持旧版 %s：%s（请先另存为 .docx / .pptx）"
                    % (path.suffix.lower(), path.name)
                )
        for path in found:
            self._add_file(path)

    def _add_file(self, path: Path):
        key = str(path.resolve()).lower()
        if key in self._paths:
            return
        self._paths.add(key)

        row = self.table.rowCount()
        self.table.insertRow(row)

        name_item = QTableWidgetItem(path.name)
        name_item.setData(Qt.UserRole, str(path))
        name_item.setToolTip(str(path))
        size_item = QTableWidgetItem(format_size(path.stat().st_size))
        result_item = QTableWidgetItem("--")
        status_item = QTableWidgetItem("等待")
        for item in (size_item, result_item, status_item):
            item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        name_item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)

        self.table.setItem(row, 0, name_item)
        self.table.setItem(row, 1, size_item)
        self.table.setItem(row, 2, result_item)
        self.table.setItem(row, 3, status_item)

        self.status_label.setText("已添加 %d 个文件，点击「开始瘦身」" % self.table.rowCount())
        self._update_buttons()

    def delete_selected(self):
        if self.worker and self.worker.isRunning():
            return
        rows = sorted({index.row() for index in self.table.selectionModel().selectedRows()}, reverse=True)
        for row in rows:
            item = self.table.item(row, 0)
            if item:
                self._paths.discard(str(item.data(Qt.UserRole)).lower())
            self.table.removeRow(row)
        self._update_buttons()
        if self.table.rowCount() == 0:
            self.status_label.setText("请添加需要瘦身的 Word / PPT / PDF 文件")

    def clear_list(self):
        if self.worker and self.worker.isRunning():
            return
        self.table.setRowCount(0)
        self._paths.clear()
        self.log_box.clear()
        self.progress.setValue(0)
        self.status_label.setText("请添加需要瘦身的 Word / PPT / PDF 文件")
        self._update_buttons()

    # ---------- 选项 ----------
    def _on_output_mode_changed(self, custom: bool):
        self.edit_out.setEnabled(custom)
        self.btn_browse.setEnabled(custom)
        if not custom:
            self.edit_out.clear()

    def pick_output_dir(self):
        folder = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if folder:
            self.edit_out.setText(folder)

    # ---------- 执行 ----------
    def start_optimize(self):
        if self.worker and self.worker.isRunning():
            return
        if self.table.rowCount() == 0:
            QMessageBox.information(self, "提示", "请先添加需要瘦身的 Word / PPT 文件。")
            return

        out_dir = None
        if self.radio_custom.isChecked():
            text = self.edit_out.text().strip()
            if not text or not os.path.isdir(text):
                QMessageBox.warning(self, "提示", "请选择有效的输出目录。")
                return
            out_dir = text

        jobs = []
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if not item:
                continue
            path = item.data(Qt.UserRole)
            jobs.append((row, path))
            self.table.item(row, 2).setText("--")
            status_item = self.table.item(row, 3)
            status_item.setText("等待")
            status_item.setForeground(COLOR_MUTED)

        options = OptimizeOptions(
            compress_images=self.chk_images.isChecked(),
            clean_redundant=self.chk_clean.isChecked(),
            image_preset=self.combo_preset.currentData(),
        )

        self.log_box.clear()
        self.progress.setValue(0)
        self.log("开始处理，共 %d 个文件" % len(jobs))
        self._set_running(True)

        self.worker = OptimizeWorker(jobs, options, out_dir, self)
        self.worker.progress.connect(self.progress.setValue)
        self.worker.log.connect(self.log)
        self.worker.file_started.connect(self._on_file_started)
        self.worker.file_finished.connect(self._on_file_finished)
        self.worker.all_finished.connect(self._on_all_finished)
        self.worker.finished.connect(self._on_worker_finished)
        self.worker.start()

    def _on_file_started(self, row: int):
        status_item = self.table.item(row, 3)
        if status_item:
            status_item.setText("处理中…")
            status_item.setForeground(COLOR_MUTED)

    def _on_file_finished(self, row: int, result: OptimizeResult):
        name_item = self.table.item(row, 0)
        result_item = self.table.item(row, 2)
        status_item = self.table.item(row, 3)
        if not (name_item and result_item and status_item):
            return

        if result.success:
            ratio = result.saved_ratio * 100
            if result.new_size < result.original_size:
                result_item.setText("-%.0f%%" % ratio)
                result_item.setForeground(COLOR_SUCCESS)
            else:
                result_item.setText("未减小")
                result_item.setForeground(COLOR_MUTED)
            status_text = "完成"
            if result.warning:
                status_text = "完成（有提示）"
            status_item.setText(status_text)
            status_item.setForeground(COLOR_SUCCESS)
            status_item.setToolTip(
                "%s → %s\n%s" % (
                    format_size(result.original_size),
                    format_size(result.new_size),
                    result.warning,
                )
            )
            self.log(
                "完成：%s  %s → %s"
                % (name_item.text(), format_size(result.original_size), format_size(result.new_size))
            )
        else:
            result_item.setText("--")
            result_item.setForeground(COLOR_MUTED)
            prefix = "跳过" if ("跳过" in result.error) else "失败"
            status_item.setText("%s：%s" % (prefix, result.error))
            status_item.setForeground(COLOR_ERROR)
            status_item.setToolTip(result.error)
            self.log("%s：%s → %s" % (prefix, name_item.text(), result.error))

    def _on_all_finished(self, total: int, ok: int, failed: int, saved: int):
        self._set_running(False)
        self.progress.setValue(100)
        self.status_label.setText(
            "处理完成：共 %d 个，成功 %d 个，失败/跳过 %d 个，共节省 %s"
            % (total, ok, failed, format_size(saved))
        )
        self.log("全部完成，共节省 %s" % format_size(saved))
        # all_finished 发出时线程可能尚未完全退出，这里先恢复开始按钮
        self.btn_start.setEnabled(self.table.rowCount() > 0)

    def _on_worker_finished(self):
        worker = self.worker
        self.worker = None
        if worker:
            worker.deleteLater()
        self._update_buttons()

    def _set_running(self, running: bool):
        for widget in (
            self.btn_add,
            self.btn_add_folder,
            self.btn_clear,
            self.btn_start,
            self.chk_images,
            self.combo_preset,
            self.chk_clean,
            self.radio_same,
            self.radio_custom,
            self.edit_out,
            self.btn_browse,
        ):
            widget.setEnabled(not running)
        if not running:
            self._on_output_mode_changed(self.radio_custom.isChecked())
            self._update_buttons()

    def _update_buttons(self):
        running = bool(self.worker and self.worker.isRunning())
        self.btn_start.setEnabled(self.table.rowCount() > 0 and not running)
        self.btn_clear.setEnabled(self.table.rowCount() > 0 and not running)
        self.btn_open_out.setEnabled(not running)

    # ---------- 其他 ----------
    def log(self, message: str):
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_box.appendPlainText("[%s] %s" % (stamp, message))

    def open_output_dir(self):
        target = None
        if self.radio_custom.isChecked() and os.path.isdir(self.edit_out.text().strip()):
            target = self.edit_out.text().strip()
        elif self.table.rowCount() > 0:
            item = self.table.item(0, 0)
            if item:
                target = str(Path(item.data(Qt.UserRole)).parent)
        if target and os.path.isdir(target):
            open_in_file_manager(target)
        else:
            QMessageBox.information(self, "提示", "暂无可打开的输出目录。")

    def _open_row_folder(self, row: int, _column: int):
        item = self.table.item(row, 0)
        if item:
            folder = str(Path(item.data(Qt.UserRole)).parent)
            if os.path.isdir(folder):
                open_in_file_manager(folder)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            self.add_paths(paths)
            event.acceptProposedAction()

    def closeEvent(self, event):
        if self.worker and self.worker.isRunning():
            QMessageBox.information(self, "提示", "正在处理文件，请等待完成后再关闭。")
            event.ignore()
            return
        event.accept()


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("Word/PPT/PDF瘦身工具")
    app.setApplicationVersion(APP_VERSION)
    app.setOrganizationName(APP_AUTHOR)
    if sys.platform == "darwin":
        app.setFont(QFont("PingFang SC", 13))
    else:
        app.setFont(QFont("Microsoft YaHei UI", 10))
    app.setStyleSheet(APP_QSS)
    icon_path = resource_path(os.path.join("assets", "icon.ico"))
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
