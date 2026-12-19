"""변환 설정, 애니메이션 타임라인 표현 및 결과용 불변 데이터 모델."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from types import MappingProxyType


class TransitionStyle(str, Enum):
    """PDF 페이지 전환 사전(/Trans) 스타일 옵션."""

    FADE = "Fade"
    WIPE = "Wipe"
    DISSOLVE = "Dissolve"
    REPLACE = "Replace"

    @property
    def korean_label(self) -> str:
        """UI에 표시할 한국어 전환 효과 명칭."""
        labels = {
            TransitionStyle.FADE: "부드럽게 디졸브 (Fade - 기본)",
            TransitionStyle.WIPE: "닦아내기 (Wipe)",
            TransitionStyle.DISSOLVE: "입자 디졸브 (Dissolve)",
            TransitionStyle.REPLACE: "즉시 전환 (효과 없음 - Replace)",
        }
        return labels[self]


class PageLabelMode(str, Enum):
    """PDF 논리 페이지 번호(/PageLabels) 표기 방식 옵션."""

    SAME_NUMBER = "same_number"
    STEP_SUFFIX = "step_suffix"
    PHYSICAL_NUMBER = "physical_number"

    @property
    def korean_label(self) -> str:
        """UI에 표시할 한국어 페이지 번호 방식 명칭."""
        labels = {
            PageLabelMode.SAME_NUMBER: "원본 슬라이드 번호 유지 (예: 1, 1, 1, 2, 2, 3)",
            PageLabelMode.STEP_SUFFIX: "슬라이드-단계 번호 병기 (예: 1-1, 1-2, 1-3, 2-1, 2-2, 3)",
            PageLabelMode.PHYSICAL_NUMBER: "물리 PDF 페이지 번호 그대로 사용 (적용 안 함)",
        }
        return labels[self]


class EffectKind(str, Enum):
    """PowerPoint 타임라인 애니메이션 효과 분류."""

    ENTRANCE = "entrance"
    EXIT = "exit"
    EMPHASIS = "emphasis"
    MOTION_PATH = "motion_path"


class TriggerKind(int, Enum):
    """PowerPoint 타임라인 효과 시작 트리거 종류."""

    ON_CLICK = 1
    WITH_PREVIOUS = 2
    AFTER_PREVIOUS = 3
    OTHER = 99


@dataclass(frozen=True)
class ShapeDescriptor:
    """슬라이드 내 개별 도형의 식별자 및 문단 개수 메타데이터."""

    shape_id: int
    paragraph_count: int = 0
    name: str = ""
    initially_visible: bool = True


@dataclass(frozen=True)
class EffectDescriptor:
    """PowerPoint MainSequence에서 추출한 단일 애니메이션 효과 정보."""

    shape_id: int
    paragraph: int
    kind: EffectKind
    trigger: TriggerKind
    effect_type: int = 0


@dataclass(frozen=True)
class StepSnapshot:
    """특정 클릭 단계 완료 시점의 도형 및 문단 가시성 불변 스냅샷."""

    step_index: int
    shape_visibility: Mapping[int, bool]
    paragraph_visibility: Mapping[int, Mapping[int, bool]]

    def __post_init__(self) -> None:
        frozen_shapes = MappingProxyType(dict(self.shape_visibility))
        frozen_paras = MappingProxyType(
            {sid: MappingProxyType(dict(pmap)) for sid, pmap in self.paragraph_visibility.items()}
        )
        object.__setattr__(self, "shape_visibility", frozen_shapes)
        object.__setattr__(self, "paragraph_visibility", frozen_paras)


@dataclass(frozen=True)
class SlideStepPlan:
    """단일 원본 슬라이드에 대한 전체 단계 분할 계획."""

    slide_number: int
    steps: tuple[StepSnapshot, ...]
    warnings: tuple[str, ...] = ()

    @property
    def step_count(self) -> int:
        """분할 생성될 총 정적 페이지 수를 반환한다."""
        return len(self.steps)


@dataclass(frozen=True)
class ConversionOptions:
    """사용자가 지정한 변환 설정 불변 객체."""

    output_dir: Path | None = None
    transition_style: TransitionStyle = TransitionStyle.FADE
    transition_duration: float = 0.25
    page_label_mode: PageLabelMode = PageLabelMode.STEP_SUFFIX
    output_suffix: str = "_애니메이션"

    def __post_init__(self) -> None:
        object.__setattr__(self, "transition_style", TransitionStyle(self.transition_style))
        object.__setattr__(self, "page_label_mode", PageLabelMode(self.page_label_mode))
        if not (0.1 - 1e-9 <= self.transition_duration <= 1.0 + 1e-9):
            raise ValueError(
                f"전환 지속시간은 0.1초에서 1.0초 사이여야 합니다: {self.transition_duration}"
            )
        invalid_chars = ('/', '\\', '..', ':', '*', '?', '"', '<', '>', '|', '\x00')
        if any(tok in self.output_suffix for tok in invalid_chars):
            raise ValueError(f"출력 접미사에 허용되지 않는 문자가 포함되어 있습니다: {self.output_suffix}")

    def resolve_output_path(self, source_pptx: Path) -> Path:
        """원본 .pptx 경로로부터 최종 생성될 PDF 파일 경로를 산출한다."""
        target_folder = self.output_dir if self.output_dir is not None else source_pptx.parent
        filename = f"{source_pptx.stem}{self.output_suffix}.pdf"
        return target_folder / filename


@dataclass(frozen=True)
class ProgressEvent:
    """변환 진행 중 GUI 또는 CLI로 전달되는 진행 상태 이벤트."""

    current_file_index: int
    total_files: int
    current_slide: int
    total_slides: int
    percent: int
    message: str


@dataclass(frozen=True)
class ConversionResult:
    """단일 프레젠테이션 파일의 최종 변환 결과 불변 객체."""

    source_pptx: Path
    output_pdf: Path
    slide_step_counts: tuple[int, ...]
    warnings: tuple[str, ...] = ()

    def __post_init__(self) -> None:
        object.__setattr__(self, "slide_step_counts", tuple(self.slide_step_counts))
        object.__setattr__(self, "warnings", tuple(self.warnings))

    @property
    def total_pdf_pages(self) -> int:
        """출력된 PDF의 총 물리 페이지 수."""
        return sum(self.slide_step_counts)
