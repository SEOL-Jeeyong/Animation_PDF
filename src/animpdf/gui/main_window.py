"""한국어 Windows 데스크톱 메인 윈도우 및 애플리케이션 실행 진입점."""

from __future__ import annotations

from datetime import datetime
import os
from pathlib import Path
import sys

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QCloseEvent, QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QComboBox,
    QDoubleSpinBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListView,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from animpdf.gui.file_list_widget import PptxDropListWidget
from animpdf.gui.styles import APP_STYLESHEET, apply_light_theme, build_light_palette
from animpdf.gui.worker import ConversionWorker
from animpdf.models import (
    ConversionOptions,
    ConversionResult,
    PageLabelMode,
    ProgressEvent,
    TransitionStyle,
)


class MainWindow(QMainWindow):
    """PPT 애니메이션 단계 분할 PDF 변환기 메인 윈도우."""

    def __init__(self, initial_files: list[Path] | None = None) -> None:
        super().__init__()
        app_inst = QApplication.instance()
        if isinstance(app_inst, QApplication):
            apply_light_theme(app_inst)

        self.setWindowTitle("PPT 애니메이션 단계 분할 PDF 변환기")
        self.resize(880, 790)
        self.setMinimumSize(780, 720)
        self.setPalette(build_light_palette())
        self.setStyleSheet(APP_STYLESHEET)

        self._worker: ConversionWorker | None = None
        self._is_converting: bool = False
        self._last_results: list[ConversionResult] = []
        self._custom_output_dir: Path | None = None

        self._build_ui()
        self._connect_signals()

        if initial_files:
            self.file_list.add_pptx_paths(initial_files)

    def _build_ui(self) -> None:
        central = QWidget(self)
        central.setObjectName("centralRoot")
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(20, 18, 20, 18)
        root_layout.setSpacing(14)

        root_layout.addLayout(self._build_header_section())
        root_layout.addWidget(self._build_file_card())
        root_layout.addWidget(self._build_options_card())
        root_layout.addWidget(self._build_progress_card(), stretch=1)
        root_layout.addLayout(self._build_action_bar())

    def _build_header_section(self) -> QVBoxLayout:
        header_layout = QVBoxLayout()
        header_layout.setSpacing(4)
        title_lbl = QLabel("PPT 애니메이션 단계 분할 PDF 변환기")
        title_lbl.setObjectName("headerTitle")
        subtitle_lbl = QLabel(
            "클릭(OnClick) 단위로 슬라이드 애니메이션 상태를 정적 벡터 페이지로 자동 분할하고, "
            "표준 PDF 전환 효과(/Trans)와 슬라이드 번호(/PageLabels)를 주입합니다."
        )
        subtitle_lbl.setObjectName("headerSubtitle")
        subtitle_lbl.setWordWrap(True)
        header_layout.addWidget(title_lbl)
        header_layout.addWidget(subtitle_lbl)
        return header_layout

    def _build_file_card(self) -> QFrame:
        file_card = self._make_card()
        file_layout = QVBoxLayout(file_card)
        file_layout.setContentsMargins(16, 14, 16, 14)
        file_layout.setSpacing(10)

        top_row = QHBoxLayout()
        sec_lbl = QLabel("변환 대상 프레젠테이션 (.pptx)")
        sec_lbl.setObjectName("sectionTitle")
        self.file_count_lbl = QLabel("등록된 파일: 0개")
        self.file_count_lbl.setObjectName("mutedHint")
        top_row.addWidget(sec_lbl)
        top_row.addStretch(1)
        top_row.addWidget(self.file_count_lbl)
        file_layout.addLayout(top_row)

        list_and_btns = QHBoxLayout()
        list_and_btns.setSpacing(10)
        self.file_list = PptxDropListWidget(self)
        self.file_list.setMinimumHeight(130)
        list_and_btns.addWidget(self.file_list, stretch=1)

        side_btns = QVBoxLayout()
        side_btns.setSpacing(8)
        self.add_files_btn = QPushButton("파일 추가...")
        self.remove_sel_btn = QPushButton("선택 제거")
        self.clear_files_btn = QPushButton("목록 비우기")
        self.remove_sel_btn.setEnabled(False)
        self.clear_files_btn.setEnabled(False)
        side_btns.addWidget(self.add_files_btn)
        side_btns.addWidget(self.remove_sel_btn)
        side_btns.addWidget(self.clear_files_btn)
        side_btns.addStretch(1)
        list_and_btns.addLayout(side_btns)

        file_layout.addLayout(list_and_btns)
        return file_card

    def _build_options_card(self) -> QFrame:
        opt_card = self._make_card()
        opt_layout = QVBoxLayout(opt_card)
        opt_layout.setContentsMargins(16, 14, 16, 14)
        opt_layout.setSpacing(12)

        sec_lbl = QLabel("변환 및 출력 설정")
        sec_lbl.setObjectName("sectionTitle")
        opt_layout.addWidget(sec_lbl)

        grid = QGridLayout()
        grid.setHorizontalSpacing(16)
        grid.setVerticalSpacing(12)

        self.same_dir_radio = QRadioButton("원본과 같은 폴더에 '파일명_애니메이션.pdf' 생성 (기본)")
        self.custom_dir_radio = QRadioButton("지정 폴더에 저장")
        self.same_dir_radio.setChecked(True)
        self._out_group = QButtonGroup(self)
        self._out_group.addButton(self.same_dir_radio)
        self._out_group.addButton(self.custom_dir_radio)

        custom_dir_row = QHBoxLayout()
        custom_dir_row.setSpacing(8)
        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setReadOnly(True)
        self.output_dir_edit.setPlaceholderText("저장할 출력 폴더를 선택하세요...")
        self.output_dir_edit.setEnabled(False)
        self.browse_dir_btn = QPushButton("폴더 선택...")
        self.browse_dir_btn.setEnabled(False)
        custom_dir_row.addWidget(self.output_dir_edit, stretch=1)
        custom_dir_row.addWidget(self.browse_dir_btn)

        out_box = QVBoxLayout()
        out_box.setContentsMargins(0, 0, 0, 4)
        out_box.setSpacing(6)
        out_box.addWidget(self.same_dir_radio)
        out_box.addWidget(self.custom_dir_radio)
        out_box.addLayout(custom_dir_row)
        grid.addWidget(QLabel("출력 위치"), 0, 0, Qt.AlignmentFlag.AlignTop)
        grid.addLayout(out_box, 0, 1, 1, 3)

        self.transition_combo = QComboBox()
        self.transition_combo.setView(QListView(self.transition_combo))
        self.transition_combo.view().setPalette(build_light_palette())
        for style in TransitionStyle:
            self.transition_combo.addItem(style.korean_label, style.value)

        self.duration_spin = QDoubleSpinBox()
        self.duration_spin.setRange(0.10, 1.00)
        self.duration_spin.setSingleStep(0.05)
        self.duration_spin.setDecimals(2)
        self.duration_spin.setValue(0.25)
        self.duration_spin.setSuffix(" 초")
        self.duration_spin.setMinimumWidth(115)

        grid.addWidget(QLabel("단계 전환 효과"), 1, 0)
        grid.addWidget(self.transition_combo, 1, 1)
        grid.addWidget(QLabel("전환 시간"), 1, 2)
        grid.addWidget(self.duration_spin, 1, 3)

        self.page_label_combo = QComboBox()
        self.page_label_combo.setView(QListView(self.page_label_combo))
        self.page_label_combo.view().setPalette(build_light_palette())
        for mode in PageLabelMode:
            self.page_label_combo.addItem(mode.korean_label, mode.value)
        # 기본 페이지 번호 표기 방식은 ConversionOptions 기본값(슬라이드-단계 번호 병기)과 동기화
        self.set_page_label_mode(ConversionOptions().page_label_mode)

        grid.addWidget(QLabel("페이지 번호 표기"), 2, 0)
        grid.addWidget(self.page_label_combo, 2, 1, 1, 3)
        grid.setColumnStretch(1, 1)

        opt_layout.addLayout(grid)
        return opt_card

    def _build_progress_card(self) -> QFrame:
        prog_card = self._make_card()
        prog_layout = QVBoxLayout(prog_card)
        prog_layout.setContentsMargins(16, 14, 16, 14)
        prog_layout.setSpacing(8)

        status_row = QHBoxLayout()
        self.status_lbl = QLabel("대기 중 - 변환할 .pptx 파일을 추가해 주세요.")
        self.status_lbl.setObjectName("sectionTitle")
        self.percent_lbl = QLabel("0%")
        self.percent_lbl.setObjectName("mutedHint")
        status_row.addWidget(self.status_lbl, stretch=1)
        status_row.addWidget(self.percent_lbl)
        prog_layout.addLayout(status_row)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(False)
        prog_layout.addWidget(self.progress_bar)

        self.log_console = QPlainTextEdit()
        self.log_console.setObjectName("logConsole")
        self.log_console.setReadOnly(True)
        self.log_console.setPlaceholderText(
            "변환 진행 로그와 슬라이드별 단계 분할 결과가 이곳에 표시됩니다."
        )
        self.log_console.setMinimumHeight(105)
        prog_layout.addWidget(self.log_console, stretch=1)
        return prog_card

    def _build_action_bar(self) -> QHBoxLayout:
        action_row = QHBoxLayout()
        action_row.setSpacing(10)

        self.open_pdf_btn = QPushButton("생성된 PDF 열기")
        self.open_folder_btn = QPushButton("출력 폴더 열기")
        self.open_pdf_btn.setEnabled(False)
        self.open_folder_btn.setEnabled(False)

        self.cancel_btn = QPushButton("변환 취소")
        self.cancel_btn.setObjectName("dangerButton")
        self.cancel_btn.setVisible(False)

        self.start_btn = QPushButton("애니메이션 PDF 변환 시작")
        self.start_btn.setObjectName("primaryButton")
        self.start_btn.setEnabled(False)

        action_row.addWidget(self.open_pdf_btn)
        action_row.addWidget(self.open_folder_btn)
        action_row.addStretch(1)
        action_row.addWidget(self.cancel_btn)
        action_row.addWidget(self.start_btn)
        return action_row

    def _make_card(self) -> QFrame:
        frame = QFrame(self)
        frame.setObjectName("cardFrame")
        return frame

    def _connect_signals(self) -> None:
        self.add_files_btn.clicked.connect(self._on_add_files_clicked)
        self.remove_sel_btn.clicked.connect(self.file_list.remove_selected_paths)
        self.clear_files_btn.clicked.connect(self.file_list.clear_all_paths)

        self.file_list.files_changed.connect(self._on_files_changed)
        self.file_list.itemSelectionChanged.connect(self._on_selection_changed)
        self.file_list.invalid_files_dropped.connect(self._on_invalid_files_dropped)

        self.same_dir_radio.toggled.connect(self._on_output_mode_toggled)
        self.browse_dir_btn.clicked.connect(self._on_browse_output_dir)
        self.transition_combo.currentIndexChanged.connect(self._on_transition_changed)

        self.start_btn.clicked.connect(self._on_start_conversion)
        self.cancel_btn.clicked.connect(self._on_cancel_conversion)
        self.open_pdf_btn.clicked.connect(self._on_open_last_pdf)
        self.open_folder_btn.clicked.connect(self._on_open_last_folder)

    # --- 공개 헬퍼 메서드 ---

    def set_transition_style(self, style: TransitionStyle) -> None:
        """콤보박스 선택을 지정한 전환 스타일로 변경한다."""
        idx = self.transition_combo.findData(style.value)
        if idx >= 0:
            self.transition_combo.setCurrentIndex(idx)

    def set_page_label_mode(self, mode: PageLabelMode) -> None:
        """콤보박스 선택을 지정한 페이지 번호 모드로 변경한다."""
        idx = self.page_label_combo.findData(mode.value)
        if idx >= 0:
            self.page_label_combo.setCurrentIndex(idx)

    def set_custom_output_dir(self, folder: Path) -> None:
        """출력 모드를 지정 폴더로 전환하고 경로를 설정한다."""
        self._custom_output_dir = folder.resolve()
        self.output_dir_edit.setText(str(self._custom_output_dir))
        self.custom_dir_radio.setChecked(True)

    def build_conversion_options(self) -> ConversionOptions:
        """현재 UI 컨트롤 상태로부터 불변 ConversionOptions 객체를 생성한다."""
        style = TransitionStyle(str(self.transition_combo.currentData()))
        mode = PageLabelMode(str(self.page_label_combo.currentData()))
        duration = round(float(self.duration_spin.value()), 2)

        output_dir: Path | None = None
        if self.custom_dir_radio.isChecked() and self._custom_output_dir is not None:
            output_dir = self._custom_output_dir

        return ConversionOptions(
            output_dir=output_dir,
            transition_style=style,
            transition_duration=duration,
            page_label_mode=mode,
        )

    # --- 내부 이벤트 핸들러 ---

    def _append_log(self, text: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_console.appendPlainText(f"[{stamp}] {text}")

    def _on_add_files_clicked(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "변환할 PowerPoint 프레젠테이션 선택",
            "",
            "PowerPoint 프레젠테이션 (*.pptx)",
        )
        if files:
            added = self.file_list.add_pptx_paths(files)
            if added > 0:
                self._append_log(f"{added}개의 .pptx 파일을 목록에 추가했습니다.")

    def _on_files_changed(self, total_count: int) -> None:
        self.file_count_lbl.setText(f"등록된 파일: {total_count}개")
        self.clear_files_btn.setEnabled(total_count > 0 and not self._is_converting)
        self.start_btn.setEnabled(total_count > 0 and not self._is_converting)
        if not self._is_converting:
            msg = (
                f"준비 완료 - 총 {total_count}개 파일 변환 가능"
                if total_count > 0
                else "대기 중 - 변환할 .pptx 파일을 추가해 주세요."
            )
            self.status_lbl.setText(msg)

    def _on_selection_changed(self) -> None:
        has_sel = len(self.file_list.selectedItems()) > 0
        self.remove_sel_btn.setEnabled(has_sel and not self._is_converting)

    def _on_invalid_files_dropped(self, rejected_names: list[str]) -> None:
        sample = ", ".join(rejected_names[:3])
        extra = f" 외 {len(rejected_names) - 3}개" if len(rejected_names) > 3 else ""
        self._append_log(f"[제외됨] .pptx 형식만 지원합니다: {sample}{extra}")

    def _on_output_mode_toggled(self, same_dir_checked: bool) -> None:
        use_custom = not same_dir_checked
        self.output_dir_edit.setEnabled(use_custom)
        self.browse_dir_btn.setEnabled(use_custom)

    def _on_browse_output_dir(self) -> None:
        chosen = QFileDialog.getExistingDirectory(self, "PDF 저장 폴더 선택")
        if chosen:
            self.set_custom_output_dir(Path(chosen))

    def _on_transition_changed(self) -> None:
        style = TransitionStyle(str(self.transition_combo.currentData()))
        self.duration_spin.setEnabled(style != TransitionStyle.REPLACE)

    def _set_busy_ui(self, busy: bool) -> None:
        self._is_converting = busy
        self.file_list.setEnabled(not busy)
        self.add_files_btn.setEnabled(not busy)
        self.remove_sel_btn.setEnabled(not busy and len(self.file_list.selectedItems()) > 0)
        self.clear_files_btn.setEnabled(not busy and len(self.file_list.get_all_paths()) > 0)
        self.same_dir_radio.setEnabled(not busy)
        self.custom_dir_radio.setEnabled(not busy)
        self.output_dir_edit.setEnabled(not busy and self.custom_dir_radio.isChecked())
        self.browse_dir_btn.setEnabled(not busy and self.custom_dir_radio.isChecked())
        self.transition_combo.setEnabled(not busy)
        cur_style = TransitionStyle(str(self.transition_combo.currentData()))
        self.duration_spin.setEnabled(not busy and cur_style != TransitionStyle.REPLACE)
        self.page_label_combo.setEnabled(not busy)
        self.start_btn.setEnabled(not busy and len(self.file_list.get_all_paths()) > 0)
        self.cancel_btn.setVisible(busy)
        self.cancel_btn.setEnabled(busy)

    def _on_start_conversion(self) -> None:
        if self._is_converting or (self._worker is not None and self._worker.isRunning()):
            return

        paths = self.file_list.get_all_paths()
        if not paths:
            return

        if self.custom_dir_radio.isChecked() and self._custom_output_dir is None:
            QMessageBox.warning(
                self,
                "출력 폴더 미지정",
                "지정 폴더에 저장 옵션을 선택하셨습니다. 먼저 [폴더 선택...] 버튼을 눌러 저장 위치를 지정해 주세요.",
            )
            return

        try:
            options = self.build_conversion_options()
            self._last_results.clear()
            self.open_pdf_btn.setEnabled(False)
            self.open_folder_btn.setEnabled(False)
            self.progress_bar.setValue(0)
            self.percent_lbl.setText("0%")
            self._set_busy_ui(True)

            self._append_log(
                f"변환 시작: 총 {len(paths)}개 파일 | "
                f"전환={options.transition_style.value}({options.transition_duration:.2f}초)"
            )

            worker = ConversionWorker(paths, options)
            worker.progress_updated.connect(self._on_worker_progress)
            worker.batch_completed.connect(self._on_worker_completed)
            worker.batch_cancelled.connect(self._on_worker_cancelled)
            worker.batch_failed.connect(self._on_worker_failed)
            worker.finished.connect(lambda w=worker: self._on_worker_thread_finished(w))
            self._worker = worker
            worker.start()
        except Exception as exc:
            self._set_busy_ui(False)
            self._append_log(f"[오류] {exc}")
            QMessageBox.critical(self, "변환 시작 오류", str(exc))

    def _on_worker_thread_finished(self, finished_worker: ConversionWorker) -> None:
        """워커 스레드 종료 시 댕글링 C++ 참조가 남지 않도록 참조를 비운 뒤 deleteLater를 호출한다."""
        if self._worker is finished_worker:
            self._worker = None
        finished_worker.deleteLater()

    def _on_cancel_conversion(self) -> None:
        if self._worker is not None and self._worker.isRunning():
            self.cancel_btn.setEnabled(False)
            self.status_lbl.setText("취소 요청됨 - 현재 슬라이드 작업 정리 중...")
            self._append_log("변환 취소 요청을 전달했습니다.")
            self._worker.request_cancel()

    def _on_worker_progress(self, event: ProgressEvent) -> None:
        self.progress_bar.setValue(event.percent)
        self.percent_lbl.setText(f"{event.percent}%")
        self.status_lbl.setText(event.message)
        self._append_log(event.message)

    def _on_worker_completed(self, results: list[ConversionResult]) -> None:
        self._set_busy_ui(False)
        self._last_results = list(results)
        self.progress_bar.setValue(100)
        self.percent_lbl.setText("100%")

        total_pdfs = len(results)
        total_pages = sum(r.total_pdf_pages for r in results)
        self.status_lbl.setText(f"변환 완료 - {total_pdfs}개 파일 (총 {total_pages}페이지 생성)")

        for res in results:
            for warn in res.warnings:
                self._append_log(f"[참고] {warn}")
            self._append_log(f"[저장됨] {res.output_pdf}")

        if results:
            self.open_pdf_btn.setEnabled(True)
            self.open_folder_btn.setEnabled(True)

    def _on_worker_cancelled(self) -> None:
        self._set_busy_ui(False)
        self.progress_bar.setValue(0)
        self.percent_lbl.setText("0%")
        self.status_lbl.setText("변환이 취소되었습니다.")
        self._append_log("사용자 요청으로 변환이 안전하게 중단되었습니다.")

    def _on_worker_failed(self, error_message: str, is_ppt_missing: bool) -> None:
        self._set_busy_ui(False)
        self.status_lbl.setText("오류 발생 - 로그를 확인해 주세요.")
        self._append_log(f"[오류] {error_message}")

        title = "Microsoft PowerPoint 필요" if is_ppt_missing else "변환 오류"
        QMessageBox.critical(self, title, error_message)

    def _on_open_last_pdf(self) -> None:
        if not self._last_results:
            return
        target = self._last_results[-1].output_pdf
        if target.is_file():
            self._open_path_in_os(target)

    def _on_open_last_folder(self) -> None:
        if not self._last_results:
            return
        folder = self._last_results[-1].output_pdf.parent
        if folder.is_dir():
            self._open_path_in_os(folder)

    @staticmethod
    def _open_path_in_os(path: Path) -> None:
        if hasattr(os, "startfile"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        else:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))

    def closeEvent(self, event: QCloseEvent) -> None:
        """창이 닫힐 때 실행 중인 변환 워커가 있으면 안전하게 취소 및 대기 후 종료한다."""
        worker = self._worker
        if worker is not None and worker.isRunning():
            worker.request_cancel()
            if not worker.wait(10000):
                event.ignore()
                return
        super().closeEvent(event)


def run_self_test() -> int:
    """패키징된 실행 파일의 핵심 런타임 모듈 로드 및 UI 초기화를 자체 검증한다."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    import pikepdf  # noqa: F401
    import pythoncom  # noqa: F401
    import win32com.client  # noqa: F401

    app = QApplication.instance() or QApplication([])
    window = MainWindow()
    _ = window.build_conversion_options()
    window.close()
    _ = app
    return 0


def run_app(argv: list[str] | None = None) -> int:
    """데스크톱 애플리케이션을 초기화하고 이벤트 루프를 실행한다."""
    args = argv if argv is not None else sys.argv
    if "--self-test" in args:
        return run_self_test()

    app = QApplication.instance() or QApplication(args)
    if isinstance(app, QApplication):
        apply_light_theme(app)
        app.setApplicationName("PPT 애니메이션 PDF 변환기")

    cli_paths = [Path(arg) for arg in args[1:] if not arg.startswith("-")]
    window = MainWindow(initial_files=cli_paths)
    window.show()
    return app.exec()
