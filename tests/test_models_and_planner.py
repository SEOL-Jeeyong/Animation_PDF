"""모델 유효성 및 타임라인 단계 분할 플래너 단위 테스트."""

from __future__ import annotations

from pathlib import Path

import pytest

from animpdf.models import (
    ConversionOptions,
    EffectDescriptor,
    EffectKind,
    PageLabelMode,
    ShapeDescriptor,
    TransitionStyle,
    TriggerKind,
)
from animpdf.timeline_planner import build_slide_plan


@pytest.mark.unit
class TestConversionOptions:
    """변환 옵션 데이터클래스 불변성 및 검증 테스트."""

    def test_default_options_match_specification(self) -> None:
        """기본 옵션(Fade, 0.25초, 슬라이드-단계 번호 병기)과 일치하는지 확인한다."""
        opts = ConversionOptions()
        assert opts.transition_style == TransitionStyle.FADE
        assert opts.transition_duration == pytest.approx(0.25)
        assert opts.page_label_mode == PageLabelMode.STEP_SUFFIX
        assert opts.output_dir is None

    @pytest.mark.parametrize("invalid_duration", [0.0, 0.05, 1.05, -0.2, 2.5])
    def test_invalid_transition_duration_raises_value_error(self, invalid_duration: float) -> None:
        """전환 지속시간이 허용 범위(0.1 - 1.0초)를 벗어나면 예외가 발생해야 한다."""
        with pytest.raises(ValueError, match="0.1"):
            ConversionOptions(transition_duration=invalid_duration)

    def test_resolve_output_path_default_and_custom_dir(self, tmp_path: Path) -> None:
        """원본 폴더 기본 출력 파일명(_애니메이션.pdf) 및 지정 출력 폴더 계산을 검증한다."""
        src = tmp_path / "강의자료.pptx"
        default_opts = ConversionOptions()
        assert default_opts.resolve_output_path(src) == tmp_path / "강의자료_애니메이션.pdf"

        out_dir = tmp_path / "출력폴더"
        custom_opts = ConversionOptions(output_dir=out_dir)
        assert custom_opts.resolve_output_path(src) == out_dir / "강의자료_애니메이션.pdf"


@pytest.mark.unit
class TestTimelinePlanner:
    """순수 파이썬 슬라이드 빌드 단계 분할 플래너 단위 테스트."""

    def test_static_slide_without_effects_produces_single_step(self) -> None:
        """애니메이션이 없는 슬라이드는 원본 상태 그대로 1단계만 생성해야 한다."""
        shapes = [ShapeDescriptor(shape_id=10, paragraph_count=2)]
        plan = build_slide_plan(slide_number=1, shapes=shapes, effects=[])

        assert plan.step_count == 1
        snap = plan.steps[0]
        assert snap.shape_visibility[10] is True
        assert snap.paragraph_visibility[10] == {1: True, 2: True}

    def test_before_onclick_effects_merge_into_base_step(self) -> None:
        """첫 OnClick 이전의 자동 효과(WithPrevious/AfterPrevious)는 베이스 스냅샷에 반영되어야 한다."""
        shapes = [
            ShapeDescriptor(shape_id=1, paragraph_count=0),
            ShapeDescriptor(shape_id=2, paragraph_count=0),
            ShapeDescriptor(shape_id=3, paragraph_count=0),
        ]
        effects = [
            EffectDescriptor(shape_id=1, paragraph=0, kind=EffectKind.ENTRANCE, trigger=TriggerKind.WITH_PREVIOUS),
            EffectDescriptor(shape_id=2, paragraph=0, kind=EffectKind.ENTRANCE, trigger=TriggerKind.AFTER_PREVIOUS),
            EffectDescriptor(shape_id=3, paragraph=0, kind=EffectKind.ENTRANCE, trigger=TriggerKind.ON_CLICK),
        ]

        plan = build_slide_plan(slide_number=1, shapes=shapes, effects=effects)
        assert plan.step_count == 2
        # 베이스 단계: 자동 실행된 1, 2는 표시, 클릭 대기 중인 3은 숨김
        assert plan.steps[0].shape_visibility == {1: True, 2: True, 3: False}
        # 클릭 1 단계: 1, 2, 3 모두 표시
        assert plan.steps[1].shape_visibility == {1: True, 2: True, 3: True}

    def test_auto_only_slide_produces_single_completed_step(self) -> None:
        """OnClick 없이 자동 실행 효과만 있는 슬라이드는 완료 상태 1장만 생성해야 한다."""
        shapes = [ShapeDescriptor(shape_id=1, paragraph_count=0)]
        effects = [
            EffectDescriptor(shape_id=1, paragraph=0, kind=EffectKind.ENTRANCE, trigger=TriggerKind.WITH_PREVIOUS),
        ]
        plan = build_slide_plan(slide_number=1, shapes=shapes, effects=effects)
        assert plan.step_count == 1
        assert plan.steps[0].shape_visibility[1] is True

    def test_entrance_then_exit_and_with_after_previous_grouping(self) -> None:
        """도형 등장 후 퇴장 전이와 WithPrevious/AfterPrevious 묶음 처리를 검증한다."""
        shapes = [
            ShapeDescriptor(shape_id=1, paragraph_count=0),  # 클릭1 등장 -> 클릭2 퇴장
            ShapeDescriptor(shape_id=2, paragraph_count=0),  # 클릭1 WithPrev 등장
            ShapeDescriptor(shape_id=3, paragraph_count=0),  # 처음부터 있다가 클릭1 AfterPrev 퇴장
            ShapeDescriptor(shape_id=4, paragraph_count=0),  # 강조만 있음 -> 항상 표시
        ]
        effects = [
            EffectDescriptor(shape_id=1, paragraph=0, kind=EffectKind.ENTRANCE, trigger=TriggerKind.ON_CLICK),
            EffectDescriptor(shape_id=2, paragraph=0, kind=EffectKind.ENTRANCE, trigger=TriggerKind.WITH_PREVIOUS),
            EffectDescriptor(shape_id=3, paragraph=0, kind=EffectKind.EXIT, trigger=TriggerKind.AFTER_PREVIOUS),
            EffectDescriptor(shape_id=4, paragraph=0, kind=EffectKind.EMPHASIS, trigger=TriggerKind.WITH_PREVIOUS),
            EffectDescriptor(shape_id=1, paragraph=0, kind=EffectKind.EXIT, trigger=TriggerKind.ON_CLICK),
        ]

        plan = build_slide_plan(slide_number=2, shapes=shapes, effects=effects)
        assert plan.step_count == 3

        # 스냅샷 0 (클릭 전): 1,2는 미등장(False), 3은 퇴장 전이므로 표시(True), 4는 강조뿐이므로 표시(True)
        assert plan.steps[0].shape_visibility == {1: False, 2: False, 3: True, 4: True}
        # 스냅샷 1 (클릭 1 완료): 1,2 등장(True), 3 퇴장(False), 4 표시(True)
        assert plan.steps[1].shape_visibility == {1: True, 2: True, 3: False, 4: True}
        # 스냅샷 2 (클릭 2 완료): 1 퇴장(False), 2 표시(True), 3 숨김(False), 4 표시(True)
        assert plan.steps[2].shape_visibility == {1: False, 2: True, 3: False, 4: True}

    def test_paragraph_build_preserves_shape_visibility_and_tracks_paragraphs(self) -> None:
        """문단별 등장 애니메이션이 있을 때 도형 자체는 숨기지 않고 문단 가시성만 순차 전환해야 한다."""
        shapes = [ShapeDescriptor(shape_id=50, paragraph_count=3)]
        effects = [
            # 1문단은 정적(효과 없음), 2문단 클릭1 등장, 3문단 클릭2 등장
            EffectDescriptor(shape_id=50, paragraph=2, kind=EffectKind.ENTRANCE, trigger=TriggerKind.ON_CLICK),
            EffectDescriptor(shape_id=50, paragraph=3, kind=EffectKind.ENTRANCE, trigger=TriggerKind.ON_CLICK),
        ]

        plan = build_slide_plan(slide_number=3, shapes=shapes, effects=effects)
        assert plan.step_count == 3
        for step in plan.steps:
            assert step.shape_visibility[50] is True

        assert plan.steps[0].paragraph_visibility[50] == {1: True, 2: False, 3: False}
        assert plan.steps[1].paragraph_visibility[50] == {1: True, 2: True, 3: False}
        assert plan.steps[2].paragraph_visibility[50] == {1: True, 2: True, 3: True}

    def test_motion_path_records_warning_without_hiding_shape(self) -> None:
        """곡선 이동 경로(Motion Path) 효과는 도형을 숨기지 않고 안전 폴백 경고를 기록해야 한다."""
        shapes = [ShapeDescriptor(shape_id=77, paragraph_count=0)]
        effects = [
            EffectDescriptor(shape_id=77, paragraph=0, kind=EffectKind.MOTION_PATH, trigger=TriggerKind.ON_CLICK),
        ]
        plan = build_slide_plan(slide_number=4, shapes=shapes, effects=effects)
        assert plan.step_count == 2
        assert plan.steps[0].shape_visibility[77] is True
        assert plan.steps[1].shape_visibility[77] is True
        assert len(plan.warnings) == 1
        assert "이동 경로" in plan.warnings[0]

    def test_paragraph_exit_effect_hides_only_target_paragraph(self) -> None:
        """문단별 퇴장(EXIT) 효과는 해당 문단만 숨기고 나머지 문단은 유지해야 한다."""
        shapes = [ShapeDescriptor(shape_id=88, paragraph_count=2)]
        effects = [
            EffectDescriptor(shape_id=88, paragraph=1, kind=EffectKind.EXIT, trigger=TriggerKind.ON_CLICK),
        ]
        plan = build_slide_plan(slide_number=5, shapes=shapes, effects=effects)
        assert plan.step_count == 2
        assert plan.steps[0].paragraph_visibility[88] == {1: True, 2: True}
        assert plan.steps[1].paragraph_visibility[88] == {1: False, 2: True}
