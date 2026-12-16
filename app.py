"""Desktop GUI for VSB VO Extractor (PySide6, macOS + Windows)."""

from __future__ import annotations

import os
from pathlib import Path
import platform
import subprocess
import sys

from PySide6.QtCore import QEvent, QObject, QThread, QUrl, Qt, Signal
from PySide6.QtGui import QColor, QDesktopServices, QDragEnterEvent, QDropEvent, QIcon, QPalette
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from parser import APP_NAME, APP_VERSION, ExtractionResult, convert_vsb_file, default_output_path


STYLESHEET = """
QMainWindow, QDialog {
    background-color: #0f172a;
    color: #f8fafc;
}
QLabel {
    color: #f8fafc;
    background: transparent;
}
QLabel#subtitle {
    color: #94a3b8;
    font-size: 11px;
}
QPushButton#versionBadge {
    background-color: #1e293b;
    color: #93c5fd;
    border: 1px solid #334155;
    border-radius: 10px;
    padding: 3px 10px;
    font-size: 11px;
    font-weight: 600;
}
QPushButton#versionBadge:hover {
    background-color: #26354d;
    border-color: #3b82f6;
    color: #dbeafe;
}
QFrame#dropZone {
    background-color: #131c31;
    border: 2px dashed #475569;
    border-radius: 12px;
}
QFrame#dropZone[dragActive="true"] {
    background-color: #172542;
    border: 2px dashed #3b82f6;
}
QFrame#dropZone[hover="true"] {
    background-color: #16223b;
    border-color: #60a5fa;
}
QLabel#dropTitle {
    color: #e2e8f0;
    font-size: 13px;
    font-weight: 600;
}
QLabel#dropHint {
    color: #94a3b8;
    font-size: 11px;
}
QCheckBox {
    color: #cbd5e1;
    font-size: 12px;
    spacing: 7px;
}
QCheckBox::indicator {
    width: 15px;
    height: 15px;
    border-radius: 4px;
    border: 1px solid #475569;
    background-color: #1e293b;
}
QCheckBox::indicator:checked {
    background-color: #3b82f6;
    border-color: #3b82f6;
}
QPushButton#primaryBtn {
    background-color: #2563eb;
    color: #ffffff;
    border: none;
    border-radius: 6px;
    padding: 5px 12px;
    font-size: 11px;
    font-weight: 600;
}
QPushButton#primaryBtn:hover {
    background-color: #3b82f6;
}
QPushButton#primaryBtn:disabled {
    background-color: #1e293b;
    color: #64748b;
}
QPushButton#ghostBtn {
    background-color: transparent;
    color: #94a3b8;
    border: 1px solid #334155;
    border-radius: 6px;
    padding: 4px 9px;
    font-size: 11px;
}
QPushButton#ghostBtn:hover {
    background-color: #1e293b;
    color: #e2e8f0;
}
QScrollArea#logScroll {
    background-color: #0b1220;
    border: 1px solid #1e293b;
    border-radius: 10px;
}
QWidget#logContainer {
    background-color: #0b1220;
}
QFrame#statusCard {
    background-color: #162033;
    border: 1px solid #26354d;
    border-radius: 8px;
}
QFrame#statusCard[clickable="true"]:hover {
    background-color: #1c2940;
    border-color: #3b82f6;
}
QPushButton#openFolderBtn {
    background-color: #1e293b;
    color: #cbd5e1;
    border: 1px solid #334155;
    border-radius: 6px;
    padding: 4px 10px;
    font-size: 11px;
    font-weight: 500;
}
QPushButton#openFolderBtn:hover {
    background-color: #2563eb;
    border-color: #3b82f6;
    color: #ffffff;
}
"""


def _resource_path(relative_path: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative_path


def reveal_in_file_manager(file_path: Path) -> None:
    """Reveal output file in Finder (macOS) or Explorer (Windows), with folder fallback."""
    target = file_path.resolve()
    system = platform.system()
    if system == "Darwin":
        if target.exists():
            subprocess.Popen(["open", "-R", str(target)])
        else:
            subprocess.Popen(["open", str(target.parent)])
    elif system == "Windows":
        if target.exists():
            subprocess.Popen(["explorer", f"/select,{target}"])
        else:
            subprocess.Popen(["explorer", str(target.parent)])
    else:
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(target.parent)))


def open_document_file(file_path: Path) -> None:
    """Open the generated .docx file in the user's default Word processor."""
    if file_path.exists():
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(file_path.resolve())))


def _extract_docx_paths_from_drop(event: QDropEvent | QDragEnterEvent) -> list[Path]:
    """Collect valid .docx file paths from a Qt drag/drop event."""
    mime = event.mimeData()
    if not mime.hasUrls():
        return []
    paths: list[Path] = []
    for url in mime.urls():
        if not url.isLocalFile():
            continue
        p = Path(url.toLocalFile())
        if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"):
            paths.append(p)
    return paths


class ConversionWorker(QObject):
    """Background worker to convert VSB .docx files without blocking the UI thread."""

    file_started = Signal(str)
    file_finished = Signal(str, object)
    file_failed = Signal(str, str)
    batch_done = Signal()

    def __init__(self, paths: list[Path]) -> None:
        super().__init__()
        self._paths = paths

    def run(self) -> None:
        for path in self._paths:
            key = str(path)
            self.file_started.emit(key)
            try:
                result = convert_vsb_file(path)
                self.file_finished.emit(key, result)
            except Exception as exc:
                self.file_failed.emit(key, str(exc))
        self.batch_done.emit()


class AboutDialog(QDialog):
    """Compact About dialog triggered by clicking the version badge."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"About {APP_NAME}")
        self.setFixedSize(360, 210)
        self.setModal(True)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(8)

        title = QLabel(f"{APP_NAME}  v{APP_VERSION}")
        title.setStyleSheet("font-size: 15px; font-weight: 700; color: #f8fafc;")
        layout.addWidget(title)

        desc = QLabel(
            "Converts Visual Storyboard (VSB) .docx files into clean, "
            "plain-text-style VO scripts containing only the Video Title, "
            "ROW numbers, and VO / Audio Transcript text.\n\n"
            "Output files are saved alongside the source file with the "
            "suffix _VO_Only.docx."
        )
        desc.setWordWrap(True)
        desc.setStyleSheet("font-size: 12px; color: #cbd5e1; line-height: 1.35;")
        layout.addWidget(desc)

        layout.addStretch(1)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        close_btn = QPushButton("Close")
        close_btn.setObjectName("primaryBtn")
        close_btn.clicked.connect(self.accept)
        btn_row.addWidget(close_btn)
        layout.addLayout(btn_row)


class DropZoneFrame(QFrame):
    """Dashed drag-and-drop zone that also triggers file selection on click."""

    files_dropped = Signal(list)
    clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("dropZone")
        self.setAcceptDrops(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setProperty("dragActive", False)
        self.setProperty("hover", False)
        self.setFixedHeight(112)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(5)
        layout.setAlignment(Qt.AlignCenter)

        icon_label = QLabel("⬇")
        icon_label.setAlignment(Qt.AlignCenter)
        icon_label.setStyleSheet("font-size: 20px; color: #60a5fa;")
        layout.addWidget(icon_label)

        title = QLabel("Drop VSB .docx file(s) here or click to browse")
        title.setObjectName("dropTitle")
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)

        hint = QLabel("Supports single & batch files  •  Saves *_VO_Only.docx in source folder")
        hint.setObjectName("dropHint")
        hint.setAlignment(Qt.AlignCenter)
        layout.addWidget(hint)

    def _refresh_style(self) -> None:
        self.style().unpolish(self)
        self.style().polish(self)

    def enterEvent(self, event: QEvent) -> None:
        self.setProperty("hover", True)
        self._refresh_style()
        super().enterEvent(event)

    def leaveEvent(self, event: QEvent) -> None:
        self.setProperty("hover", False)
        self._refresh_style()
        super().leaveEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.LeftButton:
            self.clicked.emit()
        super().mouseReleaseEvent(event)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if _extract_docx_paths_from_drop(event):
            self.setProperty("dragActive", True)
            self._refresh_style()
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self.setProperty("dragActive", False)
        self._refresh_style()
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self.setProperty("dragActive", False)
        self._refresh_style()
        paths = _extract_docx_paths_from_drop(event)
        if paths:
            event.acceptProposedAction()
            self.files_dropped.emit(paths)
        else:
            event.ignore()


class StatusCard(QFrame):
    """Single file status row showing extracted counts, output filename, and Open Folder."""

    def __init__(self, source_path: Path, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.source_path = source_path
        self.output_path: Path | None = None

        self.setObjectName("statusCard")
        self.setProperty("clickable", False)

        outer = QHBoxLayout(self)
        outer.setContentsMargins(11, 8, 10, 8)
        outer.setSpacing(10)

        self.badge = QLabel("•")
        self.badge.setFixedWidth(16)
        self.badge.setAlignment(Qt.AlignCenter)
        self.badge.setStyleSheet("font-size: 14px; font-weight: 700; color: #94a3b8;")
        outer.addWidget(self.badge)

        text_col = QVBoxLayout()
        text_col.setSpacing(2)

        self.name_label = QLabel(source_path.name)
        self.name_label.setStyleSheet("font-size: 12px; font-weight: 600; color: #f1f5f9;")
        text_col.addWidget(self.name_label)

        self.detail_label = QLabel("Queued — ready to convert")
        self.detail_label.setStyleSheet("font-size: 11px; color: #94a3b8;")
        text_col.addWidget(self.detail_label)

        outer.addLayout(text_col, stretch=1)

        reveal_tip = "Reveal in Finder" if platform.system() == "Darwin" else "Show in Explorer"
        self.open_folder_btn = QPushButton("Open Folder")
        self.open_folder_btn.setObjectName("openFolderBtn")
        self.open_folder_btn.setToolTip(reveal_tip)
        self.open_folder_btn.setCursor(Qt.PointingHandCursor)
        self.open_folder_btn.setVisible(False)
        self.open_folder_btn.clicked.connect(self._on_open_folder)
        outer.addWidget(self.open_folder_btn)

    def set_queued(self) -> None:
        self.badge.setText("○")
        self.badge.setStyleSheet("font-size: 13px; font-weight: 700; color: #60a5fa;")
        self.name_label.setText(default_output_path(self.source_path).name)
        self.detail_label.setText(f"Queued from {self.source_path.name}")
        self.detail_label.setStyleSheet("font-size: 11px; color: #94a3b8;")
        self.open_folder_btn.setVisible(False)
        self.setProperty("clickable", False)
        self.setCursor(Qt.ArrowCursor)

    def set_processing(self) -> None:
        self.badge.setText("…")
        self.badge.setStyleSheet("font-size: 13px; font-weight: 700; color: #fbbf24;")
        self.detail_label.setText("Extracting VO / Audio Transcript...")
        self.detail_label.setStyleSheet("font-size: 11px; color: #fcd34d;")

    def set_success(self, result: ExtractionResult) -> None:
        self.output_path = result.output_path
        self.badge.setText("✓")
        self.badge.setStyleSheet("font-size: 13px; font-weight: 700; color: #10b981;")
        self.name_label.setText(result.output_path.name)
        self.detail_label.setText(
            f"{result.row_count} rows • {result.vo_block_count} VO blocks  —  Click row to open"
        )
        self.detail_label.setStyleSheet("font-size: 11px; color: #6ee7b7;")
        self.setToolTip(f"Title: {result.video_title}\nOutput: {result.output_path}")
        self.open_folder_btn.setVisible(True)
        self.setProperty("clickable", True)
        self.setCursor(Qt.PointingHandCursor)
        self.style().unpolish(self)
        self.style().polish(self)

    def set_error(self, error_message: str) -> None:
        self.badge.setText("✕")
        self.badge.setStyleSheet("font-size: 13px; font-weight: 700; color: #f43f5e;")
        self.name_label.setText(self.source_path.name)
        self.detail_label.setText(f"Error: {error_message}")
        self.detail_label.setStyleSheet("font-size: 11px; color: #fda4af;")
        self.open_folder_btn.setVisible(False)

    def _on_open_folder(self) -> None:
        if self.output_path is not None:
            reveal_in_file_manager(self.output_path)

    def mouseReleaseEvent(self, event) -> None:
        if (
            event.button() == Qt.LeftButton
            and self.output_path is not None
            and not self.open_folder_btn.geometry().contains(event.pos())
        ):
            open_document_file(self.output_path)
        super().mouseReleaseEvent(event)


class MainWindow(QMainWindow):
    """Compact single-window utility for VSB VO extraction."""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.resize(520, 440)
        self.setMinimumSize(480, 400)
        self.setAcceptDrops(True)

        self._cards: dict[str, StatusCard] = {}
        self._queued_paths: list[Path] = []
        self._worker_thread: QThread | None = None
        self._worker: ConversionWorker | None = None

        self._build_ui()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)

        root = QVBoxLayout(central)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(12)

        # Header with title and clickable version badge
        header = QHBoxLayout()
        header.setSpacing(8)

        title_col = QVBoxLayout()
        title_col.setSpacing(1)
        title_lbl = QLabel(APP_NAME)
        title_lbl.setStyleSheet("font-size: 17px; font-weight: 700; color: #f8fafc;")
        title_col.addWidget(title_lbl)

        sub_lbl = QLabel("Extract clean VO transcripts from Visual Storyboard (.docx) files")
        sub_lbl.setObjectName("subtitle")
        title_col.addWidget(sub_lbl)
        header.addLayout(title_col, stretch=1)

        self.version_btn = QPushButton(f"v{APP_VERSION}")
        self.version_btn.setObjectName("versionBadge")
        self.version_btn.setCursor(Qt.PointingHandCursor)
        self.version_btn.setToolTip("About VSB VO Extractor")
        self.version_btn.clicked.connect(self._show_about)
        header.addWidget(self.version_btn, alignment=Qt.AlignTop)

        root.addLayout(header)

        # Dashed Drag & Drop Zone
        self.drop_zone = DropZoneFrame()
        self.drop_zone.files_dropped.connect(self._handle_files)
        self.drop_zone.clicked.connect(self._browse_files)
        root.addWidget(self.drop_zone)

        # Options bar: Auto-convert checkbox + Convert/Clear actions
        options_row = QHBoxLayout()
        options_row.setSpacing(8)

        self.auto_convert_cb = QCheckBox("Auto-convert immediately on drop/select")
        self.auto_convert_cb.setChecked(True)
        self.auto_convert_cb.toggled.connect(self._on_auto_convert_toggled)
        options_row.addWidget(self.auto_convert_cb, stretch=1)

        self.convert_btn = QPushButton("Convert Queued")
        self.convert_btn.setObjectName("primaryBtn")
        self.convert_btn.setCursor(Qt.PointingHandCursor)
        self.convert_btn.setVisible(False)
        self.convert_btn.clicked.connect(self._convert_queued)
        options_row.addWidget(self.convert_btn)

        self.clear_btn = QPushButton("Clear")
        self.clear_btn.setObjectName("ghostBtn")
        self.clear_btn.setCursor(Qt.PointingHandCursor)
        self.clear_btn.setVisible(False)
        self.clear_btn.clicked.connect(self._clear_list)
        options_row.addWidget(self.clear_btn)

        root.addLayout(options_row)

        # Scrollable Status / Log List
        self.scroll_area = QScrollArea()
        self.scroll_area.setObjectName("logScroll")
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        self.log_container = QWidget()
        self.log_container.setObjectName("logContainer")
        self.log_layout = QVBoxLayout(self.log_container)
        self.log_layout.setContentsMargins(8, 8, 8, 8)
        self.log_layout.setSpacing(6)

        self.empty_label = QLabel("Converted files will appear here.")
        self.empty_label.setAlignment(Qt.AlignCenter)
        self.empty_label.setStyleSheet("color: #64748b; font-size: 12px; padding: 28px;")
        self.log_layout.addWidget(self.empty_label)
        self.log_layout.addStretch(1)

        self.scroll_area.setWidget(self.log_container)
        root.addWidget(self.scroll_area, stretch=1)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if _extract_docx_paths_from_drop(event):
            self.drop_zone.setProperty("dragActive", True)
            self.drop_zone._refresh_style()
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self.drop_zone.setProperty("dragActive", False)
        self.drop_zone._refresh_style()
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self.drop_zone.setProperty("dragActive", False)
        self.drop_zone._refresh_style()
        paths = _extract_docx_paths_from_drop(event)
        if paths:
            event.acceptProposedAction()
            self._handle_files(paths)
        else:
            event.ignore()

    def _show_about(self) -> None:
        AboutDialog(self).exec()

    def _browse_files(self) -> None:
        selected, _ = QFileDialog.getOpenFileNames(
            self,
            "Select VSB .docx File(s)",
            str(Path.home()),
            "Word Documents (*.docx)",
        )
        if selected:
            paths = [Path(p) for p in selected if not Path(p).name.startswith("~$")]
            if paths:
                self._handle_files(paths)

    def _get_or_create_card(self, path: Path) -> StatusCard:
        key = str(path)
        card = self._cards.get(key)
        if card is None:
            self.empty_label.setVisible(False)
            self.clear_btn.setVisible(True)
            card = StatusCard(path)
            self._cards[key] = card
            # Insert newest cards at the top of the list
            self.log_layout.insertWidget(0, card)
        return card

    def _handle_files(self, paths: list[Path]) -> None:
        unique_paths = list(dict.fromkeys(paths))
        for p in unique_paths:
            card = self._get_or_create_card(p)
            card.set_queued()

        if self.auto_convert_cb.isChecked():
            self._start_conversion(unique_paths)
        else:
            for p in unique_paths:
                if p not in self._queued_paths:
                    self._queued_paths.append(p)
            self._refresh_convert_button()

    def _on_auto_convert_toggled(self, checked: bool) -> None:
        if checked and self._queued_paths:
            self._convert_queued()
        else:
            self._refresh_convert_button()

    def _refresh_convert_button(self) -> None:
        has_queue = bool(self._queued_paths)
        self.convert_btn.setVisible(has_queue and not self.auto_convert_cb.isChecked())
        self.convert_btn.setEnabled(has_queue and self._worker_thread is None)

    def _convert_queued(self) -> None:
        if not self._queued_paths:
            return
        batch = list(self._queued_paths)
        self._queued_paths.clear()
        self._refresh_convert_button()
        self._start_conversion(batch)

    def _start_conversion(self, paths: list[Path]) -> None:
        if self._worker_thread is not None:
            # Append to queue and let active batch finish, or start after
            for p in paths:
                if p not in self._queued_paths:
                    self._queued_paths.append(p)
            return

        self._worker_thread = QThread(self)
        self._worker = ConversionWorker(paths)
        self._worker.moveToThread(self._worker_thread)

        self._worker_thread.started.connect(self._worker.run)
        self._worker.file_started.connect(self._on_file_started)
        self._worker.file_finished.connect(self._on_file_finished)
        self._worker.file_failed.connect(self._on_file_failed)
        self._worker.batch_done.connect(self._on_batch_done)
        self._worker.batch_done.connect(self._worker_thread.quit)
        self._worker_thread.finished.connect(self._cleanup_worker)

        self._worker_thread.start()

    def _on_file_started(self, key: str) -> None:
        card = self._cards.get(key)
        if card is not None:
            card.set_processing()

    def _on_file_finished(self, key: str, result: ExtractionResult) -> None:
        card = self._cards.get(key)
        if card is not None:
            card.set_success(result)

    def _on_file_failed(self, key: str, error: str) -> None:
        card = self._cards.get(key)
        if card is not None:
            card.set_error(error)

    def _on_batch_done(self) -> None:
        pass

    def _cleanup_worker(self) -> None:
        if self._worker is not None:
            self._worker.deleteLater()
            self._worker = None
        if self._worker_thread is not None:
            self._worker_thread.deleteLater()
            self._worker_thread = None
        self._refresh_convert_button()
        if self._queued_paths and self.auto_convert_cb.isChecked():
            batch = list(self._queued_paths)
            self._queued_paths.clear()
            self._start_conversion(batch)

    def _clear_list(self) -> None:
        if self._worker_thread is not None:
            return
        self._queued_paths.clear()
        for card in self._cards.values():
            self.log_layout.removeWidget(card)
            card.deleteLater()
        self._cards.clear()
        self.empty_label.setVisible(True)
        self.clear_btn.setVisible(False)
        self._refresh_convert_button()


def _apply_dark_palette(app: QApplication) -> None:
    app.setStyle("Fusion")
    palette = QPalette()
    palette.setColor(QPalette.Window, QColor("#0f172a"))
    palette.setColor(QPalette.WindowText, QColor("#f8fafc"))
    palette.setColor(QPalette.Base, QColor("#0b1220"))
    palette.setColor(QPalette.AlternateBase, QColor("#162033"))
    palette.setColor(QPalette.Text, QColor("#f8fafc"))
    palette.setColor(QPalette.Button, QColor("#1e293b"))
    palette.setColor(QPalette.ButtonText, QColor("#f8fafc"))
    palette.setColor(QPalette.Highlight, QColor("#2563eb"))
    palette.setColor(QPalette.HighlightedText, QColor("#ffffff"))
    app.setPalette(palette)
    app.setStyleSheet(STYLESHEET)


def main() -> int:
    if platform.system() == "Windows":
        try:
            import ctypes

            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "com.ansr.vsbvoextractor"
            )
        except Exception:
            pass

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    _apply_dark_palette(app)

    for icon_rel in ("windows/app_icon.ico", "assets/app_icon.png"):
        icon_path = _resource_path(icon_rel)
        if icon_path.is_file():
            app.setWindowIcon(QIcon(str(icon_path)))
            break

    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
