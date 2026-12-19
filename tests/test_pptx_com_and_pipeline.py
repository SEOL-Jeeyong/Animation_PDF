"""PowerPoint COM 슬라이드 분해 및 전체 파이프라인 종단간(E2E) 통합 테스트."""

from __future__ import annotations

import io
from pathlib import Path
from unittest.mock import patch

from PIL import Image, ImageChops
import pikepdf
import pymupdf
import pytest

from animpdf.exceptions import ConversionCancelledError, PowerPointNotFoundError, SlideSplitError
from animpdf.models import ConversionOptions, PageLabelMode, TransitionStyle
from animpdf.pipeline import convert_pptx_batch, convert_pptx_to_pdf
from tests.conftest import sha256_file


def _render_page_image(doc: pymupdf.Document, page_index: int, dpi: int = 150) -> Image.Image:
    """PDF 특정 페이지를 RGB 이미지로 렌더링한다."""
    pix = doc[page_index].get_pixmap(dpi=dpi, alpha=False)
    return Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")


def _count_colored_pixels(img: Image.Image, target_kind: str) -> list[tuple[int, int]]:
    """렌더링된 슬라이드 이미지에서 특정 문단/도형의 고유 색상 픽셀 좌표를 추출한다."""
    px = img.load()
    width, height = img.size
    coords: list[tuple[int, int]] = []
    for y in range(height):
        for x in range(width):
            r, g, b = px[x, y]
            if target_kind == "green" and r < 70 and g > 95 and b < 70:
                coords.append((x, y))
            elif target_kind == "blue" and r < 70 and g < 70 and b > 140:
                coords.append((x, y))
            elif target_kind == "red" and r > 140 and g < 70 and b < 70:
                coords.append((x, y))
    return coords


@pytest.mark.integration
class TestEndToEndConversionPipeline:
    """실제 PowerPoint COM 및 pikepdf 연동을 포함한 종단간 변환 검증."""

    def test_full_conversion_preserves_source_and_matches_steps_trans_labels_and_zero_jitter(
        self,
        sample_pptx_bundle: tuple[Path, list[int], str],
        tmp_path: Path,
    ) -> None:
        """복합 애니메이션 PPTX 변환 시 페이지 수, 메타데이터, 원본 보호, 픽셀 무흔들림을 검증한다."""
        pptx_path, expected_counts, original_hash = sample_pptx_bundle
        out_dir = tmp_path / "out"
        options = ConversionOptions(
            output_dir=out_dir,
            transition_style=TransitionStyle.FADE,
            transition_duration=0.25,
            page_label_mode=PageLabelMode.STEP_SUFFIX,
        )

        progress_messages: list[str] = []
        result = convert_pptx_to_pdf(
            pptx_path=pptx_path,
            options=options,
            progress_callback=lambda ev: progress_messages.append(ev.message),
        )

        # 1. 원본 .pptx 파일 무결성(수정되지 않음) 검증
        assert sha256_file(pptx_path) == original_hash

        # 2. 출력 파일 경로 및 단계 수 검증: [1, 3, 4, 2] -> 총 10페이지
        assert result.output_pdf.exists()
        assert list(result.slide_step_counts) == expected_counts
        assert result.total_pdf_pages == sum(expected_counts) == 10
        assert len(progress_messages) >= 4
        # 슬라이드 4의 곡선 이동 경로 안전 폴백 경고가 기록되어야 함
        assert any("이동 경로" in w for w in result.warnings)

        # 3. pikepdf로 /Trans 사전 검증
        with pikepdf.open(result.output_pdf) as pdf:
            assert len(pdf.pages) == 10
            # 슬라이드 시작 페이지 인덱스: s1=0, s2=1, s3=4, s4=8
            slide_start_pages = {0, 1, 4, 8}
            for p_idx in range(10):
                if p_idx in slide_start_pages:
                    assert "/Trans" not in pdf.pages[p_idx]
                else:
                    trans = pdf.pages[p_idx].get("/Trans")
                    assert trans is not None
                    assert str(trans.get("/S")) == "/Fade"
                    assert float(trans.get("/D")) == pytest.approx(0.25)

        # 4. PyMuPDF로 /PageLabels 및 도형·문단 렌더링 무흔들림 검증
        with pymupdf.open(result.output_pdf) as doc:
            labels = [doc[i].get_label() for i in range(len(doc))]
            assert labels == [
                "1",
                "2-1", "2-2", "2-3",
                "3-1", "3-2", "3-3", "3-4",
                "4-1", "4-2",
            ]

            # 슬라이드 2 검증 (물리 페이지 1, 2, 3):
            # - 베이스(p1): 자동 배너 및 상시 강조 도형만 있고 도형 A는 없음
            # - 클릭1(p2): 도형 A, B, C 모두 표시
            # - 클릭2(p3): 도형 A 퇴장(사라짐), 도형 D 등장
            s2_base_text = doc[1].get_text()
            s2_click1_text = doc[2].get_text()
            s2_click2_text = doc[3].get_text()

            assert "자동 시작 배너" in s2_base_text
            assert "상시 표시 강조 도형" in s2_base_text
            assert "도형 A" not in s2_base_text

            assert "도형 A" in s2_click1_text
            assert "도형 B" in s2_click1_text
            assert "도형 C" in s2_click1_text
            assert "도형 D" not in s2_click1_text

            assert "도형 A" not in s2_click2_text
            assert "도형 B" in s2_click2_text
            assert "도형 C" in s2_click2_text
            assert "도형 D" in s2_click2_text
            assert "상시 표시 강조 도형" in s2_click2_text

            # 슬라이드 3 검증 (물리 페이지 4, 5, 6, 7): 문단별 순차 등장 & 글자 흔들림 0 픽셀 검증!
            s3_images = [_render_page_image(doc, p_idx, dpi=150) for p_idx in (4, 5, 6, 7)]

            # 1문단(초록색) 픽셀 좌표가 4단계 모든 페이지에서 단 1픽셀도 흔들리지 않고 100% 일치해야 함!
            green_step0 = _count_colored_pixels(s3_images[0], "green")
            assert len(green_step0) > 100
            for step_idx in (1, 2, 3):
                assert _count_colored_pixels(s3_images[step_idx], "green") == green_step0

            # 상단 영역(헤더 + 1문단 영역) 이미지 차분(ImageChops.difference) 검증 -> 오차 0!
            header_and_p1_box = (80, 50, 1300, 290)
            ref_crop = s3_images[0].crop(header_and_p1_box)
            for step_idx in (1, 2, 3):
                diff = ImageChops.difference(ref_crop, s3_images[step_idx].crop(header_and_p1_box))
                assert diff.getextrema() == ((0, 0), (0, 0), (0, 0))

            # 미등장 단계에서 2문단(파랑), 3문단(빨강) 및 불릿 잔상이 0개인지 검증!
            assert len(_count_colored_pixels(s3_images[0], "blue")) == 0
            assert len(_count_colored_pixels(s3_images[0], "red")) == 0

            # 클릭 1 이후 2문단(파랑)이 나타나고, 이후 단계(p6, p7)에서도 위치가 100% 고정되는지 검증!
            blue_step1 = _count_colored_pixels(s3_images[1], "blue")
            assert len(blue_step1) > 100
            assert _count_colored_pixels(s3_images[2], "blue") == blue_step1
            assert _count_colored_pixels(s3_images[3], "blue") == blue_step1

            # 클릭 1에서는 3문단(빨강)이 아직 없고, 클릭 2부터 정확히 등장하는지 검증!
            assert len(_count_colored_pixels(s3_images[1], "red")) == 0
            red_step2 = _count_colored_pixels(s3_images[2], "red")
            assert len(red_step2) > 100
            assert _count_colored_pixels(s3_images[3], "red") == red_step2

    def test_batch_conversion_handles_multiple_files(
        self,
        sample_pptx_bundle: tuple[Path, list[int], str],
        tmp_path: Path,
    ) -> None:
        """다중 파일 일괄 변환 파이프라인이 모든 파일을 정상 변환하는지 검증한다."""
        pptx_path, _, _ = sample_pptx_bundle
        copy_a = tmp_path / "발표1.pptx"
        copy_b = tmp_path / "발표2.pptx"
        copy_a.write_bytes(pptx_path.read_bytes())
        copy_b.write_bytes(pptx_path.read_bytes())

        results = convert_pptx_batch([copy_a, copy_b], ConversionOptions())
        assert len(results) == 2
        assert (tmp_path / "발표1_애니메이션.pdf").exists()
        assert (tmp_path / "발표2_애니메이션.pdf").exists()

    def test_mid_conversion_cancellation_closes_com_cleanly_without_winerror32(
        self,
        sample_pptx_bundle: tuple[Path, list[int], str],
        tmp_path: Path,
    ) -> None:
        """변환 도중 취소 플래그가 켜져도 PermissionError(WinError 32) 없이 ConversionCancelledError가 발생해야 한다."""
        pptx_path, _, _ = sample_pptx_bundle
        slide_calls = 0

        def _cancel_after_first_slide() -> bool:
            nonlocal slide_calls
            slide_calls += 1
            return slide_calls >= 2

        with pytest.raises(ConversionCancelledError):
            convert_pptx_to_pdf(
                pptx_path,
                ConversionOptions(output_dir=tmp_path),
                cancel_check=_cancel_after_first_slide,
            )

    def test_duplicated_animation_steps_preserve_original_slide_number_on_canvas(
        self,
        tmp_path: Path,
    ) -> None:
        """애니메이션 단계 분할로 슬라이드가 복제되어도 슬라이드 내부 바닥글 번호가 누적되지 않아야 한다."""
        import gc
        import pythoncom
        import win32com.client

        src_pptx = tmp_path / "numbered_anim.pptx"
        pythoncom.CoInitialize()
        was_running = False
        app = None
        pres = None
        try:
            try:
                app = win32com.client.GetActiveObject("PowerPoint.Application")
                was_running = True
            except Exception:
                app = win32com.client.Dispatch("PowerPoint.Application")

            pres = app.Presentations.Add(0)
            s1 = pres.Slides.Add(1, 2)
            s1.HeadersFooters.SlideNumber.Visible = -1
            s1.Shapes.Item(1).TextFrame.TextRange.Text = "첫 슬라이드"

            s2 = pres.Slides.Add(2, 2)
            s2.HeadersFooters.SlideNumber.Visible = -1
            s2.Shapes.Item(1).TextFrame.TextRange.Text = "애니메이션 슬라이드"
            box_a = s2.Shapes.AddShape(1, 80, 180, 180, 60)
            box_a.TextFrame.TextRange.Text = "단계A"
            box_b = s2.Shapes.AddShape(1, 300, 180, 180, 60)
            box_b.TextFrame.TextRange.Text = "단계B"
            s2.TimeLine.MainSequence.AddEffect(box_a, 2, 0, 1)
            s2.TimeLine.MainSequence.AddEffect(box_b, 2, 0, 1)

            s3 = pres.Slides.Add(3, 2)
            s3.HeadersFooters.SlideNumber.Visible = -1
            s3.Shapes.Item(1).TextFrame.TextRange.Text = "마지막 슬라이드"

            pres.SaveAs(str(src_pptx.resolve()))
            pres.Close()
            pres = None
        finally:
            if pres is not None:
                pres.Close()
            gc.collect()
            if app is not None and not was_running and int(app.Presentations.Count) == 0:
                app.Quit()
            app = None
            gc.collect()
            pythoncom.CoUninitialize()

        out_dir = tmp_path / "out"
        result = convert_pptx_to_pdf(src_pptx, ConversionOptions(output_dir=out_dir))
        assert list(result.slide_step_counts) == [1, 3, 1]

        with pymupdf.open(result.output_pdf) as doc:
            assert len(doc) == 5
            page_lines = [
                [ln.strip() for ln in doc[i].get_text().splitlines() if ln.strip()]
                for i in range(5)
            ]
            # 2번 슬라이드의 3단계 모두 캔버스 슬라이드 번호가 '2'로 유지되어야 하며, 3번 슬라이드는 '3'이어야 함
            assert "1" in page_lines[0]
            for step_page in (page_lines[1], page_lines[2], page_lines[3]):
                assert "2" in step_page
                assert "3" not in step_page
                assert "4" not in step_page
            assert "3" in page_lines[4]
            assert "5" not in page_lines[4]


@pytest.mark.unit
class TestMissingPowerPointHandling:
    """PowerPoint 미설치 및 단위 예외 시나리오 검증."""

    def test_raises_clear_korean_error_when_powerpoint_com_unavailable(
        self,
        tmp_path: Path,
    ) -> None:
        """PowerPoint COM 객체 생성 실패 시 PowerPointNotFoundError와 안내 메시지를 발생시켜야 한다."""
        dummy_pptx = tmp_path / "dummy.pptx"
        dummy_pptx.write_bytes(b"PK\x03\x04dummy")

        with patch("animpdf.pptx_com_engine._dispatch_powerpoint") as mock_dispatch:
            mock_dispatch.side_effect = PowerPointNotFoundError(
                "로컬 Windows 환경에 Microsoft PowerPoint 데스크톱 버전이 설치되어 있지 않습니다."
            )
            with pytest.raises(PowerPointNotFoundError, match="Microsoft PowerPoint"):
                convert_pptx_to_pdf(dummy_pptx, ConversionOptions())

    def test_missing_source_file_raises_slide_split_error_without_creating_dir(
        self,
        tmp_path: Path,
    ) -> None:
        """존재하지 않는 원본 파일 변환 시도 시 출력 폴더를 만들지 않고 즉시 예외를 발생시킨다."""
        non_existent = tmp_path / "nope.pptx"
        planned_out = tmp_path / "should_not_exist"
        with pytest.raises(SlideSplitError):
            convert_pptx_to_pdf(non_existent, ConversionOptions(output_dir=planned_out))
        assert not planned_out.exists()
