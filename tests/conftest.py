"""테스트 공통 픽스처 및 복합 애니메이션 테스트용 PPTX 자동 생성기."""

from __future__ import annotations

import gc
import hashlib
import os
from pathlib import Path
import subprocess
from typing import Any

import pytest


def sha256_file(path: Path) -> str:
    """파일의 SHA-256 해시값을 계산하여 원본 무결성 검증에 사용한다."""
    digest = hashlib.sha256()
    with path.open("rb") as fp:
        for chunk in iter(lambda: fp.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _check_powerpoint_running() -> bool:
    """현재 실행 중인 POWERPNT.EXE가 있는지 인코딩 무관하게 바이트 단위로 확인한다."""
    sys_root = os.environ.get("SystemRoot", r"C:\Windows")
    tasklist_exe = Path(sys_root) / "System32" / "tasklist.exe"
    if not tasklist_exe.is_file():
        return False
    proc_out = subprocess.run(
        [str(tasklist_exe), "/FI", "IMAGENAME eq POWERPNT.EXE"],
        capture_output=True,
        check=False,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    ).stdout
    return b"POWERPNT.EXE" in proc_out.upper()


def is_powerpoint_available() -> bool:
    """로컬 환경에 Microsoft PowerPoint COM 서버가 설치되어 있는지 확인한다."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False

    pythoncom.CoInitialize()
    app = None
    already_running = True
    try:
        already_running = _check_powerpoint_running()
        app = win32com.client.Dispatch("PowerPoint.Application")
        _ = app.Version
        return True
    except Exception:
        return False
    finally:
        if app is not None and not already_running:
            try:
                if int(app.Presentations.Count) == 0:
                    app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def _populate_slide_1_static(pres: Any) -> None:
    """슬라이드 1: 정적 표지 + 그룹 도형 + 번호 매기기 텍스트 상자."""
    s1 = pres.Slides.Add(1, 12)
    title_box = s1.Shapes.AddShape(1, 60, 120, 600, 100)
    title_box.Fill.ForeColor.RGB = 0x5A2A1E
    title_box.TextFrame.TextRange.Text = "표지: 정적 슬라이드 검증"
    title_box.TextFrame2.TextRange.Font.Size = 32
    title_box.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0xFFFFFF

    badge_a = s1.Shapes.AddShape(1, 60, 250, 120, 40)
    badge_b = s1.Shapes.AddShape(1, 200, 250, 120, 40)
    s1.Shapes.Range([badge_a.Name, badge_b.Name]).Group()

    num_box = s1.Shapes.AddTextbox(1, 60, 310, 400, 90)
    num_box.TextFrame.TextRange.Text = "항목 일\r항목 이"
    num_box.TextFrame2.TextRange.ParagraphFormat.Bullet.Type = 2


def _populate_slide_2_shapes(pres: Any) -> None:
    """슬라이드 2: Before-OnClick 자동 배너 + 도형 등장/퇴장 + WithPrevious/AfterPrevious + 강조."""
    s2 = pres.Slides.Add(2, 12)
    seq2 = s2.TimeLine.MainSequence

    banner = s2.Shapes.AddShape(1, 50, 30, 620, 50)
    banner.Fill.ForeColor.RGB = 0x333333
    banner.TextFrame.TextRange.Text = "자동 시작 배너"
    seq2.AddEffect(banner, 10, 0, 2)

    emp_box = s2.Shapes.AddShape(1, 50, 100, 180, 70)
    emp_box.Fill.ForeColor.RGB = 0x228822
    emp_box.TextFrame.TextRange.Text = "상시 표시 강조 도형"

    box_a = s2.Shapes.AddShape(1, 260, 100, 180, 70)
    box_a.Fill.ForeColor.RGB = 0x0000CC
    box_a.TextFrame.TextRange.Text = "도형 A (클릭1 등장 후 클릭2 퇴장)"

    box_b = s2.Shapes.AddShape(1, 470, 100, 180, 70)
    box_b.Fill.ForeColor.RGB = 0xCC4400
    box_b.TextFrame.TextRange.Text = "도형 B (클릭1 WithPrev)"

    box_c = s2.Shapes.AddShape(1, 260, 200, 180, 70)
    box_c.Fill.ForeColor.RGB = 0x0088AA
    box_c.TextFrame.TextRange.Text = "도형 C (클릭1 AfterPrev)"

    box_d = s2.Shapes.AddShape(1, 470, 200, 180, 70)
    box_d.Fill.ForeColor.RGB = 0x880088
    box_d.TextFrame.TextRange.Text = "도형 D (클릭2 WithPrev 등장)"

    seq2.AddEffect(box_a, 10, 0, 1)
    seq2.AddEffect(box_b, 2, 0, 2)
    seq2.AddEffect(box_c, 1, 0, 3)
    seq2.AddEffect(emp_box, 63, 0, 2)

    eff_exit_a = seq2.AddEffect(box_a, 10, 0, 1)
    eff_exit_a.Exit = -1
    seq2.AddEffect(box_d, 10, 0, 2)


def _populate_slide_3_paragraphs(pres: Any) -> None:
    """슬라이드 3: AutoFit 텍스트 상자 내 고정 1문단 + 2-4문단 순차 등장 (무흔들림 픽셀 검증)."""
    s3 = pres.Slides.Add(3, 12)
    seq3 = s3.TimeLine.MainSequence

    header3 = s3.Shapes.AddTextbox(1, 50, 30, 600, 50)
    header3.TextFrame.TextRange.Text = "문단별 빌드 레이아웃 고정 테스트"
    header3.TextFrame2.TextRange.Font.Size = 26
    header3.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0x111111

    bullet_box = s3.Shapes.AddShape(1, 50, 100, 620, 320)
    bullet_box.Fill.ForeColor.RGB = 0xFFFFFF
    bullet_box.Line.ForeColor.RGB = 0xDDDDDD
    bullet_box.TextFrame2.AutoSize = 2
    bullet_box.TextFrame2.VerticalAnchor = 1

    tr3 = bullet_box.TextFrame.TextRange
    tr3.Text = (
        "첫 번째 기준 문단은 슬라이드 시작부터 고정 위치에 표시됩니다\r"
        "두 번째 문단은 첫 클릭에 나타나며 여러 줄로 줄바꿈되어도 위 문단을 흔들지 않습니다\r"
        "세 번째 문단은 두 번째 클릭에 정확한 들여쓰기로 등장합니다\r"
        "네 번째 마지막 문단은 세 번째 클릭에 등장하여 빌드를 완성합니다"
    )
    tr3.ParagraphFormat.Bullet.Visible = -1
    bullet_box.TextFrame2.TextRange.Font.Size = 22
    paragraphs = bullet_box.TextFrame2.TextRange.Paragraphs
    paragraphs.Item(1).Font.Fill.ForeColor.RGB = 0x008800
    paragraphs.Item(2).Font.Fill.ForeColor.RGB = 0xCC0000
    paragraphs.Item(3).Font.Fill.ForeColor.RGB = 0x0000CC
    paragraphs.Item(4).Font.Fill.ForeColor.RGB = 0x663300

    seq3.AddEffect(bullet_box, 10, 1, 1)
    for idx in range(seq3.Count, 0, -1):
        ef = seq3.Item(idx)
        try:
            p_no = int(ef.Paragraph)
        except Exception:
            p_no = 0
        if p_no <= 1:
            ef.Delete()
    for idx in range(1, seq3.Count + 1):
        seq3.Item(idx).Timing.TriggerType = 1


def _populate_slide_4_motion_path(pres: Any) -> None:
    """슬라이드 4: 곡선 이동 경로(Motion Path) 및 도형 등장 폴백 검증."""
    s4 = pres.Slides.Add(4, 12)
    seq4 = s4.TimeLine.MainSequence

    mover = s4.Shapes.AddShape(1, 80, 150, 160, 70)
    mover.Fill.ForeColor.RGB = 0x446688
    mover.TextFrame.TextRange.Text = "곡선 이동 도형"

    reveal4 = s4.Shapes.AddShape(1, 320, 150, 200, 70)
    reveal4.Fill.ForeColor.RGB = 0x225588
    reveal4.TextFrame.TextRange.Text = "이동과 함께 등장"

    seq4.AddEffect(mover, 121, 0, 1)
    seq4.AddEffect(reveal4, 10, 0, 2)


def create_complex_animated_pptx(target_path: Path) -> list[int]:
    """검증용 복합 애니메이션 프레젠테이션(.pptx)을 생성하고 예상 단계 수 배열을 반환한다."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    already_running = True
    app = None
    pres = None
    try:
        already_running = _check_powerpoint_running()
        app = win32com.client.Dispatch("PowerPoint.Application")
        pres = app.Presentations.Add(0)
        _populate_slide_1_static(pres)
        _populate_slide_2_shapes(pres)
        _populate_slide_3_paragraphs(pres)
        _populate_slide_4_motion_path(pres)
        pres.SaveAs(str(target_path.resolve()))
        return [1, 3, 4, 2]
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
            pres = None
        gc.collect()
        if app is not None and not already_running:
            try:
                if int(app.Presentations.Count) == 0:
                    app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


@pytest.fixture(scope="session")
def sample_pptx_bundle(tmp_path_factory: pytest.TempPathFactory) -> tuple[Path, list[int], str]:
    """세션 단위로 복합 애니메이션 테스트 .pptx를 생성하고 (경로, 예상 단계수, 원본 해시)를 반환한다."""
    if not is_powerpoint_available():
        pytest.skip("로컬 Microsoft PowerPoint 데스크톱 버전이 설치되어 있지 않습니다.")

    out_dir = tmp_path_factory.mktemp("pptx_fixtures")
    pptx_path = out_dir / "complex_animation_sample.pptx"
    expected_counts = create_complex_animated_pptx(pptx_path)
    original_hash = sha256_file(pptx_path)
    return pptx_path, expected_counts, original_hash
