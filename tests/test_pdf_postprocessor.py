"""pikepdf 기반 PDF /Trans 및 /PageLabels 후처리 엔진 단위 테스트."""

from __future__ import annotations

from pathlib import Path

import pikepdf
import pymupdf
import pytest

from animpdf.models import ConversionOptions, PageLabelMode, TransitionStyle
from animpdf.pdf_postprocessor import apply_pdf_metadata


def _make_blank_pdf(path: Path, total_pages: int) -> None:
    """지정된 페이지 수의 빈 테스트용 PDF를 생성한다."""
    pdf = pikepdf.Pdf.new()
    for _ in range(total_pages):
        pdf.add_blank_page(page_size=(720, 405))
    pdf.save(path)


@pytest.mark.unit
class TestPdfPostProcessor:
    """PDF 전환 사전(/Trans) 및 페이지 번호(/PageLabels) 주입 검증."""

    @pytest.mark.parametrize(
        ("style", "expected_pdf_name"),
        [
            (TransitionStyle.FADE, "/Fade"),
            (TransitionStyle.WIPE, "/Wipe"),
            (TransitionStyle.DISSOLVE, "/Dissolve"),
        ],
    )
    def test_injects_trans_dictionary_only_on_intra_slide_steps(
        self,
        tmp_path: Path,
        style: TransitionStyle,
        expected_pdf_name: str,
    ) -> None:
        """같은 슬라이드 내 연속 단계 페이지에만 /Trans 사전이 정확히 주입되어야 한다."""
        pdf_path = tmp_path / "trans_test.pdf"
        # 슬라이드1(1장: p0), 슬라이드2(3장: p1, p2, p3), 슬라이드3(2장: p4, p5) -> 총 6장
        step_counts = [1, 3, 2]
        _make_blank_pdf(pdf_path, sum(step_counts))

        opts = ConversionOptions(
            transition_style=style,
            transition_duration=0.35,
            page_label_mode=PageLabelMode.SAME_NUMBER,
        )
        apply_pdf_metadata(pdf_path, step_counts, opts)

        with pikepdf.open(pdf_path) as pdf:
            # 슬라이드 시작 베이스 페이지들(0, 1, 4)에는 단계 전환 /Trans가 없어야 함
            for start_idx in (0, 1, 4):
                assert "/Trans" not in pdf.pages[start_idx]

            # 슬라이드 내 후속 단계 페이지들(2, 3, 5)에는 /Trans 사전이 주입되어야 함
            for step_idx in (2, 3, 5):
                trans = pdf.pages[step_idx].get("/Trans")
                assert trans is not None
                assert str(trans.get("/Type")) == "/Trans"
                assert str(trans.get("/S")) == expected_pdf_name
                assert float(trans.get("/D")) == pytest.approx(0.35)

    def test_replace_transition_removes_or_omits_trans_dictionary(self, tmp_path: Path) -> None:
        """Replace(즉시 전환) 선택 시 단계 페이지에 전환 효과가 없어야 한다."""
        pdf_path = tmp_path / "replace_test.pdf"
        step_counts = [2, 2]
        _make_blank_pdf(pdf_path, 4)

        opts = ConversionOptions(transition_style=TransitionStyle.REPLACE)
        apply_pdf_metadata(pdf_path, step_counts, opts)

        with pikepdf.open(pdf_path) as pdf:
            for page in pdf.pages:
                assert "/Trans" not in page

    def test_page_labels_same_number_mode(self, tmp_path: Path) -> None:
        """동일 번호 유지 모드(기본): 1, 1, 1, 2, 2, 3 형태로 라벨링되어야 한다."""
        pdf_path = tmp_path / "labels_same.pdf"
        step_counts = [3, 2, 1]
        _make_blank_pdf(pdf_path, 6)

        opts = ConversionOptions(page_label_mode=PageLabelMode.SAME_NUMBER)
        apply_pdf_metadata(pdf_path, step_counts, opts)

        with pymupdf.open(pdf_path) as doc:
            labels = [doc[i].get_label() for i in range(len(doc))]
        assert labels == ["1", "1", "1", "2", "2", "3"]

    def test_page_labels_step_suffix_mode(self, tmp_path: Path) -> None:
        """단계 번호 병기 모드: 1-1, 1-2, 1-3, 2-1, 2-2, 3 형태로 라벨링되어야 한다."""
        pdf_path = tmp_path / "labels_step.pdf"
        step_counts = [3, 2, 1]
        _make_blank_pdf(pdf_path, 6)

        opts = ConversionOptions(page_label_mode=PageLabelMode.STEP_SUFFIX)
        apply_pdf_metadata(pdf_path, step_counts, opts)

        with pymupdf.open(pdf_path) as doc:
            labels = [doc[i].get_label() for i in range(len(doc))]
        assert labels == ["1-1", "1-2", "1-3", "2-1", "2-2", "3"]

    def test_page_labels_physical_number_mode_leaves_no_custom_labels(self, tmp_path: Path) -> None:
        """원본 물리 번호 유지 모드: /PageLabels 사전을 주입하지 않아야 한다."""
        pdf_path = tmp_path / "labels_physical.pdf"
        step_counts = [3, 2, 1]
        _make_blank_pdf(pdf_path, 6)

        opts = ConversionOptions(page_label_mode=PageLabelMode.PHYSICAL_NUMBER)
        apply_pdf_metadata(pdf_path, step_counts, opts)

        with pikepdf.open(pdf_path) as pdf:
            assert "/PageLabels" not in pdf.Root

    def test_mismatched_page_count_raises_error(self, tmp_path: Path) -> None:
        """PDF 실제 페이지 수와 slide_step_counts 합계가 다르면 예외가 발생해야 한다."""
        from animpdf.exceptions import PdfPostProcessError

        pdf_path = tmp_path / "mismatch.pdf"
        _make_blank_pdf(pdf_path, 4)

        with pytest.raises(PdfPostProcessError):
            apply_pdf_metadata(pdf_path, [1, 2], ConversionOptions())
