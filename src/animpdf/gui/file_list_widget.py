"""단일 및 다중 .pptx 드래그 앤 드롭을 지원하는 파일 목록 위젯."""

from __future__ import annotations

from collections.abc import Iterable
from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import (
    QDragEnterEvent,
    QDragLeaveEvent,
    QDragMoveEvent,
    QDropEvent,
    QPainter,
    QPaintEvent,
)
from PySide6.QtWidgets import QAbstractItemView, QListWidget, QListWidgetItem, QWidget


class PptxDropListWidget(QListWidget):
    """PowerPoint(.pptx) 파일 전용 드래그 앤 드롭 목록 위젯."""

    files_changed = Signal(int)
    invalid_files_dropped = Signal(list)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("pptxDropList")
        self.setAcceptDrops(True)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setAlternatingRowColors(False)
        self._paths: list[Path] = []

    def get_all_paths(self) -> list[Path]:
        """현재 등록된 모든 .pptx 파일의 정규화된 경로 리스트를 반환한다."""
        return list(self._paths)

    def add_pptx_paths(self, candidates: Iterable[Path | str]) -> int:
        """경로 목록 중 유효한 .pptx 파일만 중복 없이 추가하고 추가된 개수를 반환한다."""
        existing = set(self._paths)
        added_count = 0
        rejected: list[str] = []

        for raw in candidates:
            path = Path(raw)
            if path.is_dir():
                for child in sorted(path.glob("*.pptx")):
                    if not child.is_file() or child.name.startswith("~$"):
                        continue
                    resolved = child.resolve()
                    if resolved not in existing:
                        self._append_item(resolved)
                        existing.add(resolved)
                        added_count += 1
                continue

            if not path.is_file():
                rejected.append(str(path))
                continue

            if path.suffix.lower() != ".pptx" or path.name.startswith("~$"):
                rejected.append(path.name)
                continue

            resolved = path.resolve()
            if resolved not in existing:
                self._append_item(resolved)
                existing.add(resolved)
                added_count += 1

        if rejected:
            self.invalid_files_dropped.emit(rejected)
        if added_count > 0:
            self.files_changed.emit(len(self._paths))
        self.viewport().update()
        return added_count

    def _append_item(self, resolved_path: Path) -> None:
        self._paths.append(resolved_path)
        display_text = f"{resolved_path.name}   ({resolved_path.parent})"
        item = QListWidgetItem(display_text)
        item.setData(Qt.ItemDataRole.UserRole, str(resolved_path))
        item.setToolTip(str(resolved_path))
        self.addItem(item)

    def remove_selected_paths(self) -> int:
        """선택된 항목들을 목록에서 제거하고 제거된 개수를 반환한다."""
        selected_items = self.selectedItems()
        if not selected_items:
            return 0

        to_remove = {Path(item.data(Qt.ItemDataRole.UserRole)) for item in selected_items}
        self._paths = [p for p in self._paths if p not in to_remove]
        for item in selected_items:
            self.takeItem(self.row(item))

        self.files_changed.emit(len(self._paths))
        self.viewport().update()
        return len(selected_items)

    def clear_all_paths(self) -> None:
        """등록된 모든 파일을 초기화한다."""
        self._paths.clear()
        self.clear()
        self.files_changed.emit(0)
        self.viewport().update()

    def _set_drag_highlight(self, active: bool) -> None:
        self.setProperty("dragActive", "true" if active else "false")
        self.style().unpolish(self)
        self.style().polish(self)
        self.viewport().update()

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self._set_drag_highlight(True)
        else:
            event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event: QDragLeaveEvent) -> None:
        self._set_drag_highlight(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self._set_drag_highlight(False)
        if not event.mimeData().hasUrls():
            event.ignore()
            return

        dropped_paths = [
            Path(url.toLocalFile())
            for url in event.mimeData().urls()
            if url.isLocalFile()
        ]
        self.add_pptx_paths(dropped_paths)
        event.acceptProposedAction()

    def paintEvent(self, event: QPaintEvent) -> None:
        super().paintEvent(event)
        if self.count() > 0:
            return

        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing)
        pen = painter.pen()
        pen.setColor(Qt.GlobalColor.darkGray)
        painter.setPen(pen)
        hint_text = (
            "여기에 PowerPoint(.pptx) 파일 또는 폴더를 끌어다 놓거나\n"
            "우측의 [파일 추가] 버튼을 눌러 변환할 문서를 등록하세요."
        )
        painter.drawText(self.viewport().rect(), Qt.AlignmentFlag.AlignCenter, hint_text)
        painter.end()
