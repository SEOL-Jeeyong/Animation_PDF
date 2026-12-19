"""UI 응답성을 유지하며 백그라운드에서 PowerPoint COM 변환을 수행하는 QThread 워커."""

from __future__ import annotations

from pathlib import Path
import threading

from PySide6.QtCore import QThread, Signal

from animpdf.exceptions import ConversionCancelledError, PowerPointNotFoundError
from animpdf.models import ConversionOptions, ConversionResult, ProgressEvent
from animpdf.pipeline import convert_pptx_batch


class ConversionWorker(QThread):
    """다중 .pptx 파일 변환을 백그라운드 스레드에서 실행하고 시그널을 전달한다."""

    progress_updated = Signal(object)
    batch_completed = Signal(list)
    batch_cancelled = Signal()
    batch_failed = Signal(str, bool)

    def __init__(
        self,
        pptx_paths: list[Path],
        options: ConversionOptions,
    ) -> None:
        super().__init__()
        self._pptx_paths = list(pptx_paths)
        self._options = options
        self._cancel_event = threading.Event()

    def request_cancel(self) -> None:
        """진행 중인 변환 작업에 취소 플래그를 설정한다."""
        self._cancel_event.set()

    def is_cancel_requested(self) -> bool:
        """취소 요청 여부를 반환한다."""
        return self._cancel_event.is_set()

    def run(self) -> None:
        """백그라운드 스레드 진입점 (내부 파이프라인에서 CoInitialize/CoUninitialize 수행)."""
        try:
            results: list[ConversionResult] = convert_pptx_batch(
                pptx_paths=self._pptx_paths,
                options=self._options,
                progress_callback=self._on_progress,
                cancel_check=self.is_cancel_requested,
            )
            self.batch_completed.emit(results)
        except ConversionCancelledError:
            self.batch_cancelled.emit()
        except PowerPointNotFoundError as exc:
            self.batch_failed.emit(str(exc), True)
        except Exception as exc:
            self.batch_failed.emit(str(exc), False)

    def _on_progress(self, event: ProgressEvent) -> None:
        self.progress_updated.emit(event)
