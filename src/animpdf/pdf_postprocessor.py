"""pikepdf를 사용하여 PDF 전환 사전(/Trans)과 논리 페이지 번호(/PageLabels)를 주입하는 모듈."""

from __future__ import annotations

from collections.abc import Sequence
from decimal import Decimal
from pathlib import Path
import tempfile

import pikepdf

from animpdf.exceptions import PdfPostProcessError
from animpdf.models import ConversionOptions, PageLabelMode, TransitionStyle


_TRANSITION_NAME_MAP: dict[TransitionStyle, pikepdf.Name] = {
    TransitionStyle.FADE: pikepdf.Name.Fade,
    TransitionStyle.WIPE: pikepdf.Name.Wipe,
    TransitionStyle.DISSOLVE: pikepdf.Name.Dissolve,
}


def _build_trans_dictionary(options: ConversionOptions) -> pikepdf.Dictionary | None:
    """변환 옵션에 대응하는 ISO 32000 /Trans 사전을 생성한다."""
    if options.transition_style == TransitionStyle.REPLACE:
        return None

    style_name = _TRANSITION_NAME_MAP[options.transition_style]
    duration_val = Decimal(f"{options.transition_duration:.2f}")
    return pikepdf.Dictionary(
        Type=pikepdf.Name.Trans,
        S=style_name,
        D=duration_val,
    )


def _build_page_labels_nums(
    slide_step_counts: Sequence[int],
    mode: PageLabelMode,
) -> pikepdf.Array | None:
    """슬라이드별 단계 수 배열로부터 ISO 32000 /PageLabels /Nums 배열을 생성한다."""
    if mode == PageLabelMode.PHYSICAL_NUMBER:
        return None

    nums_entries: list[int | pikepdf.Dictionary] = []
    physical_index = 0

    for slide_no, step_count in enumerate(slide_step_counts, start=1):
        if mode == PageLabelMode.SAME_NUMBER:
            for offset in range(step_count):
                nums_entries.append(physical_index + offset)
                nums_entries.append(
                    pikepdf.Dictionary(
                        Type=pikepdf.Name.PageLabel,
                        S=pikepdf.Name.D,
                        St=slide_no,
                    )
                )
        elif mode == PageLabelMode.STEP_SUFFIX:
            label_dict = (
                pikepdf.Dictionary(Type=pikepdf.Name.PageLabel, S=pikepdf.Name.D, St=slide_no)
                if step_count == 1
                else pikepdf.Dictionary(
                    Type=pikepdf.Name.PageLabel,
                    P=f"{slide_no}-",
                    S=pikepdf.Name.D,
                    St=1,
                )
            )
            nums_entries.extend([physical_index, label_dict])

        physical_index += step_count

    return pikepdf.Array(nums_entries)


def _inject_page_transitions(
    pdf: pikepdf.Pdf,
    slide_step_counts: Sequence[int],
    trans_dict: pikepdf.Dictionary | None,
) -> None:
    """각 슬라이드의 후속 단계 페이지에만 전환 사전을 주입한다."""
    cursor = 0
    for step_count in slide_step_counts:
        if "/Trans" in pdf.pages[cursor]:
            del pdf.pages[cursor]["/Trans"]

        for offset in range(1, step_count):
            page = pdf.pages[cursor + offset]
            if trans_dict is None:
                if "/Trans" in page:
                    del page["/Trans"]
            else:
                page.Trans = pikepdf.Dictionary(trans_dict)

        cursor += step_count


def apply_pdf_metadata(
    pdf_path: Path,
    slide_step_counts: Sequence[int],
    options: ConversionOptions,
) -> None:
    """생성된 벡터 PDF에 단계 간 전환 효과(/Trans)와 논리 페이지 번호(/PageLabels)를 주입한다."""
    if not pdf_path.is_file():
        raise PdfPostProcessError(f"후처리할 PDF 파일을 찾을 수 없습니다: {pdf_path}")

    if not slide_step_counts or any(count < 1 for count in slide_step_counts):
        raise PdfPostProcessError(
            f"슬라이드 단계 수 목록이 비어 있거나 잘못된 값을 포함합니다: {list(slide_step_counts)}"
        )

    expected_pages = sum(slide_step_counts)
    with tempfile.NamedTemporaryFile(
        dir=pdf_path.parent,
        prefix=".animpdf_meta_",
        suffix=".tmp.pdf",
        delete=False,
    ) as tmp_fp:
        tmp_output = Path(tmp_fp.name)

    try:
        with pikepdf.open(pdf_path) as pdf:
            actual_pages = len(pdf.pages)
            if actual_pages != expected_pages:
                raise PdfPostProcessError(
                    f"PDF 페이지 수({actual_pages})가 슬라이드 단계 합계({expected_pages})와 일치하지 않습니다."
                )

            _inject_page_transitions(pdf, slide_step_counts, _build_trans_dictionary(options))

            nums_array = _build_page_labels_nums(slide_step_counts, options.page_label_mode)
            if nums_array is None:
                if "/PageLabels" in pdf.Root:
                    del pdf.Root["/PageLabels"]
            else:
                pdf.Root.PageLabels = pikepdf.Dictionary(Nums=nums_array)

            pdf.save(tmp_output)

        tmp_output.replace(pdf_path)
    except PdfPostProcessError:
        tmp_output.unlink(missing_ok=True)
        raise
    except Exception as exc:
        tmp_output.unlink(missing_ok=True)
        raise PdfPostProcessError(f"PDF 메타데이터 주입 중 오류가 발생했습니다: {exc}") from exc
