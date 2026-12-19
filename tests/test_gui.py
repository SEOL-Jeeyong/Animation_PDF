"""PySide6 한국어 데스크톱 GUI 위젯 및 옵션 연동 헤드리스 테스트."""

from __future__ import annotations

import os
from pathlib import Path
from unittest.mock import patch
import warnings

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import QApplication, QMessageBox
import pytest

from animpdf.gui.main_window import MainWindow, run_self_test
from animpdf.gui.worker import ConversionWorker
from animpdf.models import (
    ConversionOptions,
    ConversionResult,
    PageLabelMode,
    ProgressEvent,
    TransitionStyle,
)


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    """모듈 단위 QApplication 인스턴스를 생성한다."""
    instance = QApplication.instance()
    if instance is None:
        instance = QApplication([])
    return instance  # type: ignore[return-value]


@pytest.mark.gui
class TestDesktopGui:
    """데스크톱 메인 윈도우 UI 상태, 파일 목록 및 옵션 매핑 검증."""

    def test_window_initializes_with_korean_defaults(self, qapp: QApplication) -> None:
        """초기 실행 시 한국어 제목과 명세서 기본 옵션(실제 Enum 타입)이 설정되어야 한다."""
        win = MainWindow()
        assert "PDF" in win.windowTitle()

        opts = win.build_conversion_options()
        assert isinstance(opts.transition_style, TransitionStyle)
        assert isinstance(opts.page_label_mode, PageLabelMode)
        assert opts.transition_style == TransitionStyle.FADE
        assert opts.transition_duration == pytest.approx(0.25)
        assert opts.page_label_mode == PageLabelMode.STEP_SUFFIX
        assert opts.output_dir is None

        # OS 다크 모드 간섭 방지: 콤보박스 팝업 뷰 팔레트 텍스트가 어두운 색상(명도 < 80)이어야 함
        from PySide6.QtGui import QPalette

        popup_text_color = win.transition_combo.view().palette().color(QPalette.ColorRole.Text)
        assert popup_text_color.lightness() < 80
        win_text_color = win.palette().color(QPalette.ColorRole.WindowText)
        assert win_text_color.lightness() < 80

    def test_file_list_accepts_only_pptx_and_prevents_duplicates(
        self,
        qapp: QApplication,
        tmp_path: Path,
    ) -> None:
        """파일 목록 위젯은 실제 .pptx 파일만 중복 없이 추가해야 한다."""
        win = MainWindow()
        valid_a = tmp_path / "a.pptx"
        valid_b = tmp_path / "b.PPTX"
        fake_dir = tmp_path / "folder.pptx"
        invalid_txt = tmp_path / "note.txt"
        valid_a.write_bytes(b"dummy")
        valid_b.write_bytes(b"dummy")
        fake_dir.mkdir()
        invalid_txt.write_text("ignore", encoding="utf-8")

        added = win.file_list.add_pptx_paths([valid_a, invalid_txt, fake_dir, valid_b, valid_a])
        assert added == 2
        assert win.file_list.get_all_paths() == [valid_a.resolve(), valid_b.resolve()]

        win.file_list.clear_all_paths()
        assert win.file_list.get_all_paths() == []

    def test_option_controls_reflect_into_conversion_options(
        self,
        qapp: QApplication,
        tmp_path: Path,
    ) -> None:
        """전환 효과, 전환 시간, 페이지 번호 방식, 지정 폴더 UI 변경이 옵션 객체에 반영되어야 한다."""
        win = MainWindow()
        win.set_transition_style(TransitionStyle.WIPE)
        win.duration_spin.setValue(0.6)
        win.set_page_label_mode(PageLabelMode.SAME_NUMBER)
        win.set_custom_output_dir(tmp_path)

        opts = win.build_conversion_options()
        assert isinstance(opts.transition_style, TransitionStyle)
        assert isinstance(opts.page_label_mode, PageLabelMode)
        assert opts.transition_style == TransitionStyle.WIPE
        assert opts.transition_duration == pytest.approx(0.6)
        assert opts.page_label_mode == PageLabelMode.SAME_NUMBER
        assert opts.output_dir == tmp_path

    def test_directory_add_selection_removal_and_drop_events(
        self,
        qapp: QApplication,
        tmp_path: Path,
    ) -> None:
        """폴더 일괄 추가, 선택 항목 제거, 드래그 앤 드롭 이벤트, Replace 시 시간 비활성화를 검증한다."""
        win = MainWindow()
        win.show()
        qapp.processEvents()

        sub = tmp_path / "deck_folder"
        sub.mkdir()
        p1 = sub / "one.pptx"
        p2 = sub / "two.pptx"
        temp_lock = sub / "~$one.pptx"
        p1.write_bytes(b"1")
        p2.write_bytes(b"2")
        temp_lock.write_bytes(b"lock")

        added = win.file_list.add_pptx_paths([sub, tmp_path / "missing.pptx"])
        assert added == 2

        win.file_list.item(0).setSelected(True)
        qapp.processEvents()
        assert win.remove_sel_btn.isEnabled()
        removed = win.file_list.remove_selected_paths()
        assert removed == 1
        assert len(win.file_list.get_all_paths()) == 1

        p3 = tmp_path / "dropped.pptx"
        p3.write_bytes(b"3")
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(str(p3))])

        with warnings.catch_warnings():
            warnings.simplefilter("ignore", DeprecationWarning)
            drag_enter = QDragEnterEvent(
                QPointF(10, 10).toPoint(),
                Qt.DropAction.CopyAction,
                mime,
                Qt.MouseButton.LeftButton,
                Qt.KeyboardModifier.NoModifier,
            )
        win.file_list.dragEnterEvent(drag_enter)

        drop_ev = QDropEvent(
            QPointF(10, 10),
            Qt.DropAction.CopyAction,
            mime,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win.file_list.dropEvent(drop_ev)
        assert len(win.file_list.get_all_paths()) == 2

        win.set_transition_style(TransitionStyle.REPLACE)
        assert not win.duration_spin.isEnabled()
        win.close()

    def test_worker_lifecycle_close_event_and_self_test(
        self,
        qapp: QApplication,
        tmp_path: Path,
    ) -> None:
        """비동기 ConversionWorker 실행, 진행률·완료·취소·실패·창 닫기 및 self-test를 검증한다."""
        src_pptx = tmp_path / "sample.pptx"
        out_pdf = tmp_path / "sample_애니메이션.pdf"
        src_pptx.write_bytes(b"pptx")
        out_pdf.write_bytes(b"%PDF-1.4")

        win = MainWindow(initial_files=[src_pptx])
        fake_res = ConversionResult(
            source_pptx=src_pptx,
            output_pdf=out_pdf,
            slide_step_counts=(1, 2),
            warnings=("슬라이드 2: 참고 경고",),
        )

        with patch("animpdf.gui.worker.convert_pptx_batch") as mock_batch:
            def _fake_convert(
                pptx_paths: list[Path],
                options: ConversionOptions,
                progress_callback: object,
                cancel_check: object,
            ) -> list[ConversionResult]:
                _ = (pptx_paths, options, cancel_check)
                if callable(progress_callback):
                    progress_callback(
                        ProgressEvent(
                            current_file_index=1,
                            total_files=1,
                            current_slide=1,
                            total_slides=2,
                            percent=50,
                            message="절반 진행 중",
                        )
                    )
                return [fake_res]

            mock_batch.side_effect = _fake_convert
            win._on_start_conversion()
            assert win._worker is not None
            win._worker.wait(5000)
            qapp.processEvents()
            qapp.sendPostedEvents()
            qapp.processEvents()

            # deleteLater 플러시 후 두 번째 연속 변환 시작 시 RuntimeError(댕글링 C++ 참조)가 없어야 함
            assert win._worker is None
            win._on_start_conversion()
            if win._worker is not None:
                win._worker.wait(5000)
            qapp.processEvents()
            qapp.sendPostedEvents()
            qapp.processEvents()

        assert win.progress_bar.value() == 100
        assert win.open_pdf_btn.isEnabled()
        assert win.open_folder_btn.isEnabled()

        with patch.object(MainWindow, "_open_path_in_os") as mock_open:
            win._on_open_last_pdf()
            win._on_open_last_folder()
            assert mock_open.call_count == 2

        worker = ConversionWorker([src_pptx], ConversionOptions())
        worker.request_cancel()
        assert worker.is_cancel_requested()
        worker.run()

        win._on_worker_cancelled()
        assert win.progress_bar.value() == 0

        with patch.object(QMessageBox, "critical") as mock_crit:
            win._on_worker_failed("PowerPoint 미설치 테스트", True)
            mock_crit.assert_called_once()

        win.close()
        assert run_self_test() == 0
