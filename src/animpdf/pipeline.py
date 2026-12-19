"""단일 및 다중 PPTX 파일을 애니메이션 단계 분할 PDF로 변환하는 오케스트레이션 파이프라인."""

from __future__ import annotations

from collections.abc import Callable, Sequence
from pathlib import Path
import shutil
import tempfile

from animpdf.exceptions import ConversionCancelledError, SlideSplitError
from animpdf.models import ConversionOptions, ConversionResult, ProgressEvent
from animpdf.pdf_postprocessor import apply_pdf_metadata
from animpdf.pptx_com_engine import split_and_export_raw_pdf


ProgressCallback = Callable[[ProgressEvent], None]
CancelCheck = Callable[[], bool]


def _atomic_publish_pdf(stage_pdf: Path, final_pdf_path: Path) -> None:
    """임시 완료된 PDF를 동일 볼륨 임시 파일을 거쳐 최종 경로에 원자적으로 교체 저장한다."""
    final_pdf_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        dir=final_pdf_path.parent,
        prefix=".animpdf_out_",
        suffix=".tmp.pdf",
        delete=False,
    ) as tmp_fp:
        tmp_dest = Path(tmp_fp.name)

    try:
        shutil.copyfile(stage_pdf, tmp_dest)
        tmp_dest.replace(final_pdf_path)
    except Exception:
        tmp_dest.unlink(missing_ok=True)
        raise


def convert_pptx_to_pdf(
    pptx_path: Path,
    options: ConversionOptions | None = None,
    progress_callback: ProgressCallback | None = None,
    cancel_check: CancelCheck | None = None,
    *,
    file_index: int = 1,
    total_files: int = 1,
) -> ConversionResult:
    """단일 .pptx 파일을 단계 분할하고 /Trans 및 /PageLabels를 주입한 최종 PDF를 생성한다."""
    resolved_options = options if options is not None else ConversionOptions()
    source_path = pptx_path.resolve()
    if not source_path.is_file():
        raise SlideSplitError(f"변환할 원본 파일을 찾을 수 없습니다: {source_path}")

    final_pdf_path = resolved_options.resolve_output_path(source_path).resolve()

    def _emit(slide_no: int, total_slides: int, pct: int, msg: str) -> None:
        if progress_callback is not None:
            progress_callback(
                ProgressEvent(
                    current_file_index=file_index,
                    total_files=total_files,
                    current_slide=slide_no,
                    total_slides=total_slides,
                    percent=max(0, min(100, pct)),
                    message=msg,
                )
            )

    _emit(0, 0, 5, f"[{source_path.name}] 임시 작업 사본 생성 및 PowerPoint 분석 준비 중...")

    with tempfile.TemporaryDirectory(prefix="animpdf_stage_", ignore_cleanup_errors=True) as stage_dir:
        stage_pdf = Path(stage_dir) / "stage_output.pdf"

        def _on_slide_done(cur_slide: int, total_slides: int, step_cnt: int) -> None:
            ratio = int(10 + (cur_slide / max(1, total_slides)) * 70)
            _emit(
                cur_slide,
                total_slides,
                ratio,
                f"[{source_path.name}] 슬라이드 {cur_slide}/{total_slides} 분해 완료 ({step_cnt}단계)",
            )

        slide_step_counts, warnings = split_and_export_raw_pdf(
            source_pptx=source_path,
            raw_pdf_output=stage_pdf,
            slide_progress_cb=_on_slide_done,
            cancel_check=cancel_check,
        )

        if cancel_check is not None and cancel_check():
            raise ConversionCancelledError("사용자에 의해 변환이 취소되었습니다.")

        total_slides = len(slide_step_counts)
        style_name = resolved_options.transition_style.value
        _emit(
            total_slides,
            total_slides,
            88,
            f"[{source_path.name}] PDF 전환 효과({style_name}) 및 페이지 번호 주입 중...",
        )

        apply_pdf_metadata(stage_pdf, slide_step_counts, resolved_options)
        _atomic_publish_pdf(stage_pdf, final_pdf_path)

    total_pages = sum(slide_step_counts)
    _emit(
        len(slide_step_counts),
        len(slide_step_counts),
        100,
        f"[{source_path.name}] 변환 완료 -> {final_pdf_path.name} "
        f"(원본 {len(slide_step_counts)}장 -> PDF {total_pages}페이지)",
    )

    return ConversionResult(
        source_pptx=source_path,
        output_pdf=final_pdf_path,
        slide_step_counts=tuple(slide_step_counts),
        warnings=tuple(warnings),
    )


def convert_pptx_batch(
    pptx_paths: Sequence[Path],
    options: ConversionOptions | None = None,
    progress_callback: ProgressCallback | None = None,
    cancel_check: CancelCheck | None = None,
) -> list[ConversionResult]:
    """여러 개의 .pptx 파일을 순차적으로 일괄 변환한다."""
    resolved_options = options if options is not None else ConversionOptions()
    total_files = len(pptx_paths)
    results: list[ConversionResult] = []

    for idx, path in enumerate(pptx_paths, start=1):
        if cancel_check is not None and cancel_check():
            raise ConversionCancelledError("사용자에 의해 일괄 변환이 취소되었습니다.")

        def _batch_progress(ev: ProgressEvent, file_idx: int = idx) -> None:
            if progress_callback is None:
                return
            overall_pct = int(((file_idx - 1) * 100 + ev.percent) / max(1, total_files))
            progress_callback(
                ProgressEvent(
                    current_file_index=file_idx,
                    total_files=total_files,
                    current_slide=ev.current_slide,
                    total_slides=ev.total_slides,
                    percent=overall_pct,
                    message=ev.message,
                )
            )

        res = convert_pptx_to_pdf(
            pptx_path=path,
            options=resolved_options,
            progress_callback=_batch_progress,
            cancel_check=cancel_check,
            file_index=idx,
            total_files=total_files,
        )
        results.append(res)

    return results
