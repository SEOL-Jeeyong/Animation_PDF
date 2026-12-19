"""pywin32 COM 기반 Microsoft PowerPoint 슬라이드 분해 및 벡터 PDF 출력 엔진."""

from __future__ import annotations

from collections.abc import Callable
import gc
import logging
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
from typing import Any

from animpdf.exceptions import (
    ConversionCancelledError,
    PowerPointNotFoundError,
    SlideSplitError,
)
from animpdf.models import (
    EffectDescriptor,
    EffectKind,
    ShapeDescriptor,
    SlideStepPlan,
    StepSnapshot,
    TriggerKind,
)
from animpdf.slide_number_freezer import freeze_slide_numbers_in_pptx
from animpdf.timeline_planner import build_slide_plan

logger = logging.getLogger(__name__)

# PowerPoint / Office MSO 상수 정의
_MSO_FALSE = 0
_MSO_TRUE = -1
_MSO_GROUP = 6
_MSO_AUTO_SIZE_NONE = 0
_MSO_BULLET_UNNUMBERED = 1
_MSO_BULLET_NUMBERED = 2
_MSO_ANIM_TYPE_MOTION = 1
_MSO_ANIM_TYPE_SET = 8
_MSO_ANIM_VISIBILITY = 8
_PP_FIXED_FORMAT_TYPE_PDF = 2
_PP_FIXED_FORMAT_INTENT_PRINT = 2
_PP_PRINT_HANDOUT_VERTICAL_FIRST = 1
_PP_PRINT_OUTPUT_SLIDES = 1
_PP_PRINT_ALL = 1


def _has_existing_powerpoint_instance() -> bool:
    """변환 시작 전 현재 세션에 실행 중인 PowerPoint 인스턴스가 있는지 콘솔 깜빡임 없이 확인한다."""
    try:
        import win32com.client

        _ = win32com.client.GetActiveObject("PowerPoint.Application")
        return True
    except Exception:
        pass

    sys_root = os.environ.get("SystemRoot", r"C:\Windows")
    tasklist_exe = Path(sys_root) / "System32" / "tasklist.exe"
    if not tasklist_exe.is_file():
        return False

    try:
        no_window_flag = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        result = subprocess.run(
            [str(tasklist_exe), "/FI", "IMAGENAME eq POWERPNT.EXE"],
            capture_output=True,
            check=False,
            creationflags=no_window_flag,
        )
        return b"POWERPNT.EXE" in result.stdout.upper()
    except Exception as exc:
        logger.debug("기존 PowerPoint 프로세스 조회 실패: %s", exc)
        return True


def _dispatch_powerpoint() -> Any:
    """PowerPoint COM 애플리케이션 인스턴스를 생성한다."""
    try:
        import win32com.client
    except ImportError as exc:
        raise PowerPointNotFoundError(
            "pywin32 라이브러리가 설치되어 있지 않아 PowerPoint와 연동할 수 없습니다."
        ) from exc

    try:
        return win32com.client.Dispatch("PowerPoint.Application")
    except Exception as exc:
        raise PowerPointNotFoundError(
            "로컬 Windows 환경에 Microsoft PowerPoint 데스크톱 버전이 설치되어 있지 않거나 "
            "COM 자동화 권한을 얻을 수 없습니다. Office 데스크톱 설치 상태를 확인해 주세요."
        ) from exc


def _collect_shapes_map(slide: Any) -> dict[int, Any]:
    """슬라이드 내 최상위 도형 및 그룹 내부 하위 도형을 재귀적으로 수집하여 ID 맵을 반환한다."""
    shape_map: dict[int, Any] = {}

    def _visit(shape_obj: Any) -> None:
        try:
            sid = int(shape_obj.Id)
            shape_map[sid] = shape_obj
        except Exception as exc:
            logger.debug("도형 ID 조회 건너뜀: %s", exc)
            return

        try:
            if int(shape_obj.Type) == _MSO_GROUP:
                group_items = shape_obj.GroupItems
                for idx in range(1, int(group_items.Count) + 1):
                    _visit(group_items.Item(idx))
        except Exception as exc:
            logger.debug("그룹 내부 도형 탐색 건너뜀: %s", exc)

    shapes = slide.Shapes
    for idx in range(1, int(shapes.Count) + 1):
        _visit(shapes.Item(idx))
    return shape_map


def _get_paragraph_count(shape: Any) -> int:
    """도형에 텍스트 프레임이 존재하면 문단 개수를 안전하게 반환한다."""
    try:
        if int(shape.HasTextFrame):
            return int(shape.TextFrame2.TextRange.Paragraphs.Count)
    except Exception:
        pass
    return 0


def _safe_get_shape_name(shape: Any) -> str:
    """COM 예외 없이 도형 이름을 안전하게 조회한다."""
    try:
        return str(shape.Name)
    except Exception:
        return ""


def _safe_is_shape_visible(shape: Any) -> bool:
    """도형의 초기 Visible 상태를 안전하게 조회한다."""
    try:
        return int(shape.Visible) != _MSO_FALSE
    except Exception:
        return True


def _safe_get_effect_int(effect: Any, attr_name: str, default: int = 0) -> int:
    """COM Effect의 정수형 속성을 예외 없이 읽는다."""
    try:
        val = int(getattr(effect, attr_name))
        return val
    except Exception:
        return default


def _classify_effect_kind(effect: Any) -> EffectKind:
    """COM Effect 객체의 Exit 플래그 및 Behaviors를 검사하여 정확한 효과 유형을 판별한다."""
    if _safe_get_effect_int(effect, "Exit", 0) == _MSO_TRUE:
        return EffectKind.EXIT

    has_visibility_set = False
    has_motion_behavior = False
    try:
        behaviors = effect.Behaviors
        for b_idx in range(1, int(behaviors.Count) + 1):
            beh = behaviors.Item(b_idx)
            b_type = int(beh.Type)
            if b_type == _MSO_ANIM_TYPE_MOTION:
                has_motion_behavior = True
            elif b_type == _MSO_ANIM_TYPE_SET:
                try:
                    if int(beh.SetEffect.Property) == _MSO_ANIM_VISIBILITY:
                        has_visibility_set = True
                except Exception:
                    pass
    except Exception as exc:
        logger.debug("Effect Behaviors 분석 보조 폴백 사용: %s", exc)

    if has_visibility_set:
        return EffectKind.ENTRANCE
    if has_motion_behavior:
        return EffectKind.MOTION_PATH

    eff_type = _safe_get_effect_int(effect, "EffectType", 0)
    if 1 <= eff_type <= 53:
        return EffectKind.ENTRANCE
    return EffectKind.EMPHASIS


def _classify_trigger(effect: Any) -> TriggerKind:
    """COM Effect.Timing.TriggerType 값을 TriggerKind 열거형으로 변환한다."""
    try:
        raw = int(effect.Timing.TriggerType)
        if raw in (1, 2, 3):
            return TriggerKind(raw)
    except Exception:
        pass
    return TriggerKind.OTHER


def _extract_slide_plan(slide: Any, logical_slide_no: int) -> SlideStepPlan:
    """슬라이드 COM 객체로부터 도형 및 MainSequence를 분석해 단계 분할 계획을 생성한다."""
    shape_map = _collect_shapes_map(slide)
    shape_descriptors = [
        ShapeDescriptor(
            shape_id=sid,
            paragraph_count=_get_paragraph_count(sh),
            name=_safe_get_shape_name(sh),
            initially_visible=_safe_is_shape_visible(sh),
        )
        for sid, sh in shape_map.items()
    ]

    effect_descriptors: list[EffectDescriptor] = []
    seq = slide.TimeLine.MainSequence
    for idx in range(1, int(seq.Count) + 1):
        eff = seq.Item(idx)
        try:
            target_shape_id = int(eff.Shape.Id)
        except Exception:
            continue

        raw_para = _safe_get_effect_int(eff, "Paragraph", 0)
        effect_descriptors.append(
            EffectDescriptor(
                shape_id=target_shape_id,
                paragraph=raw_para if raw_para > 0 else 0,
                kind=_classify_effect_kind(eff),
                trigger=_classify_trigger(eff),
                effect_type=_safe_get_effect_int(eff, "EffectType", 0),
            )
        )

    return build_slide_plan(
        slide_number=logical_slide_no,
        shapes=shape_descriptors,
        effects=effect_descriptors,
    )


def _freeze_text_layout_before_clone(slide: Any) -> None:
    """슬라이드 복제 전 번호 매기기 시작값과 AutoSize를 고정해 레이아웃 흔들림을 방지한다."""
    shape_map = _collect_shapes_map(slide)
    for shape in shape_map.values():
        try:
            if not int(shape.HasTextFrame):
                continue
            tf2 = shape.TextFrame2
            paragraphs = tf2.TextRange.Paragraphs
            for p_idx in range(1, int(paragraphs.Count) + 1):
                bul = paragraphs.Item(p_idx).ParagraphFormat.Bullet
                try:
                    if int(bul.Visible) and int(bul.Type) == _MSO_BULLET_NUMBERED:
                        bul.StartValue = int(bul.Number)
                except Exception:
                    pass
            tf2.AutoSize = _MSO_AUTO_SIZE_NONE
            shape.TextFrame.AutoSize = _MSO_AUTO_SIZE_NONE
        except Exception as exc:
            logger.debug("텍스트 레이아웃 고정 건너뜀: %s", exc)


def _clear_slide_animations(slide: Any) -> None:
    """분해된 정적 슬라이드에서 메인 및 인터랙티브 애니메이션 시퀀스를 모두 제거한다."""
    for seq_attr in ("MainSequence", "InteractiveSequences"):
        try:
            seq_col = getattr(slide.TimeLine, seq_attr)
            while int(seq_col.Count) > 0:
                seq_col.Item(1).Delete()
        except Exception:
            pass


def _make_font_transparent(font_obj: Any) -> None:
    """단일 Font2 객체의 채우기·선·그림자·강조 효과를 투명화한다."""
    try:
        font_obj.Fill.Transparency = 1.0
    except Exception:
        pass
    for attr, zero_val in (
        ("UnderlineStyle", 0),
        ("StrikeThrough", _MSO_FALSE),
        ("DoubleStrikeThrough", _MSO_FALSE),
    ):
        try:
            setattr(font_obj, attr, zero_val)
        except Exception:
            pass
    for sub_attr in ("Line", "Shadow"):
        try:
            getattr(font_obj, sub_attr).Visible = _MSO_FALSE
        except Exception:
            pass
    try:
        font_obj.Glow.Radius = 0.0
    except Exception:
        pass
    try:
        font_obj.Highlight.Transparency = 1.0
    except Exception:
        pass


def _hide_paragraph_preserving_layout(shape: Any, paragraph_index: int) -> None:
    """문단의 텍스트 위치·줄바꿈·들여쓰기를 100% 보존한 채 텍스트와 불릿 가시성만 투명화한다."""
    paragraphs = shape.TextFrame2.TextRange.Paragraphs
    if paragraph_index < 1 or paragraph_index > int(paragraphs.Count):
        return

    para = paragraphs.Item(paragraph_index)
    bul = para.ParagraphFormat.Bullet
    try:
        if int(bul.Visible):
            font_name = bul.Font.Name
            rel_size = bul.RelativeSize
            if int(bul.Type) != _MSO_BULLET_UNNUMBERED:
                bul.Type = _MSO_BULLET_UNNUMBERED
            bul.Character = 32
            bul.Font.Name = font_name
            bul.RelativeSize = rel_size
    except Exception:
        try:
            bul.Visible = _MSO_FALSE
        except Exception:
            pass

    _make_font_transparent(para.Font)
    try:
        runs = para.Runs
        for r_idx in range(1, int(runs.Count) + 1):
            _make_font_transparent(runs.Item(r_idx).Font)
    except Exception:
        pass


def _apply_snapshot_to_slide(slide: Any, snapshot: StepSnapshot) -> None:
    """복제된 단일 슬라이드에 특정 클릭 단계의 도형/문단 가시성 스냅샷을 반영한다."""
    shape_map = _collect_shapes_map(slide)

    for shape_id, is_visible in snapshot.shape_visibility.items():
        shape = shape_map.get(shape_id)
        if shape is None:
            continue

        if not is_visible:
            try:
                shape.Visible = _MSO_FALSE
            except Exception as exc:
                logger.debug("도형 숨김 처리 실패(ID=%s): %s", shape_id, exc)
            continue

        try:
            shape.Visible = _MSO_TRUE
        except Exception:
            pass

        para_map = snapshot.paragraph_visibility.get(shape_id)
        if not para_map:
            continue

        for p_idx, p_visible in para_map.items():
            if not p_visible:
                try:
                    _hide_paragraph_preserving_layout(shape, p_idx)
                except Exception as exc:
                    logger.debug("문단 투명화 실패(ID=%s, P=%s): %s", shape_id, p_idx, exc)


def _prune_hidden_slides(pres: Any) -> list[str]:
    """발표 대상에서 제외되는 숨김 슬라이드를 임시 사본에서 제거하고 안내 경고를 반환한다."""
    total = int(pres.Slides.Count)
    hidden_indices: list[int] = []
    for idx in range(total, 0, -1):
        try:
            if int(pres.Slides.Item(idx).SlideShowTransition.Hidden) != _MSO_FALSE:
                hidden_indices.append(idx)
        except Exception:
            continue

    if not hidden_indices:
        return []
    if len(hidden_indices) == total:
        # 모든 슬라이드가 숨김 상태이면 내보내기 시 포함되도록 숨김 속성을 해제한다
        for idx in hidden_indices:
            pres.Slides.Item(idx).SlideShowTransition.Hidden = _MSO_FALSE
        return ["모든 슬라이드가 숨김 상태여서 숨김을 해제하고 전체 슬라이드를 변환했습니다."]

    for idx in hidden_indices:
        pres.Slides.Item(idx).Delete()
    return [f"숨김 설정된 슬라이드 {len(hidden_indices)}장은 발표용 PDF에서 제외되었습니다."]


def _expand_presentation_slides(
    pres: Any,
    slide_progress_cb: Callable[[int, int, int], None] | None,
    cancel_check: Callable[[], bool] | None,
) -> tuple[list[int], list[str]]:
    """프레젠테이션 내 모든 표시 슬라이드를 클릭 단계별로 복제·분해한다."""
    warnings = _prune_hidden_slides(pres)
    orig_count = int(pres.Slides.Count)
    if orig_count == 0:
        raise SlideSplitError("프레젠테이션에 변환 가능한 슬라이드가 없습니다.")

    orig_slide_ids = [int(pres.Slides.Item(i).SlideID) for i in range(1, orig_count + 1)]
    slide_step_counts: list[int] = []

    for logical_idx, slide_id in enumerate(orig_slide_ids, start=1):
        if cancel_check is not None and cancel_check():
            raise ConversionCancelledError("사용자에 의해 변환이 취소되었습니다.")

        base_slide = pres.Slides.FindBySlideID(slide_id)
        plan = _extract_slide_plan(base_slide, logical_idx)
        warnings.extend(plan.warnings)

        _freeze_text_layout_before_clone(base_slide)
        _clear_slide_animations(base_slide)

        step_slides = [base_slide]
        cur_slide = base_slide
        for _ in range(plan.step_count - 1):
            dup_slide = cur_slide.Duplicate().Item(1)
            step_slides.append(dup_slide)
            cur_slide = dup_slide

        for step_obj, snap in zip(step_slides, plan.steps, strict=True):
            _apply_snapshot_to_slide(step_obj, snap)

        slide_step_counts.append(plan.step_count)
        if slide_progress_cb is not None:
            slide_progress_cb(logical_idx, orig_count, plan.step_count)

    return slide_step_counts, warnings


def _export_presentation_pdf(pres: Any, raw_pdf_output: Path) -> None:
    """분해 완료된 프레젠테이션을 고품질 벡터 PDF로 내보낸다."""
    raw_pdf_output.parent.mkdir(parents=True, exist_ok=True)
    total_expanded = int(pres.Slides.Count)
    print_range = pres.PrintOptions.Ranges.Add(1, total_expanded)
    pres.ExportAsFixedFormat(
        str(raw_pdf_output.resolve()),
        _PP_FIXED_FORMAT_TYPE_PDF,
        _PP_FIXED_FORMAT_INTENT_PRINT,
        _MSO_FALSE,
        _PP_PRINT_HANDOUT_VERTICAL_FIRST,
        _PP_PRINT_OUTPUT_SLIDES,
        _MSO_FALSE,
        print_range,
        _PP_PRINT_ALL,
        "",
        False,
        True,
        True,
        True,
        False,
    )


def split_and_export_raw_pdf(
    source_pptx: Path,
    raw_pdf_output: Path,
    slide_progress_cb: Callable[[int, int, int], None] | None = None,
    cancel_check: Callable[[], bool] | None = None,
) -> tuple[list[int], list[str]]:
    """임시 사본에서 PowerPoint 슬라이드를 클릭 단계별로 분해한 뒤 고품질 벡터 PDF로 내보낸다."""
    if not source_pptx.is_file():
        raise SlideSplitError(f"원본 프레젠테이션 파일을 찾을 수 없습니다: {source_pptx}")

    try:
        import pythoncom
    except ImportError as exc:
        raise PowerPointNotFoundError(
            "pythoncom 모듈을 불러올 수 없습니다. pywin32 설치를 확인해 주세요."
        ) from exc

    # 임시 디렉터리를 COM 생명주기 바깥에 두어 pres.Close() 완료 후 안전하게 삭제되도록 보장한다
    with tempfile.TemporaryDirectory(prefix="animpdf_", ignore_cleanup_errors=True) as tmp_dir_str:
        working_pptx = Path(tmp_dir_str) / "working.pptx"
        shutil.copyfile(source_pptx, working_pptx)

        com_initialized = False
        try:
            pythoncom.CoInitialize()
            com_initialized = True
        except Exception as exc:
            logger.debug("CoInitialize 상태 확인: %s", exc)

        was_running = _has_existing_powerpoint_instance()
        app = None
        pres = None

        try:
            app = _dispatch_powerpoint()
            freeze_slide_numbers_in_pptx(working_pptx)
            pres = app.Presentations.Open(
                str(working_pptx.resolve()),
                _MSO_FALSE,
                _MSO_FALSE,
                _MSO_FALSE,
            )

            slide_step_counts, warnings = _expand_presentation_slides(
                pres,
                slide_progress_cb,
                cancel_check,
            )

            if cancel_check is not None and cancel_check():
                raise ConversionCancelledError("사용자에 의해 변환이 취소되었습니다.")

            _export_presentation_pdf(pres, raw_pdf_output)
            pres.Saved = _MSO_TRUE
            pres.Close()
            pres = None
            return slide_step_counts, warnings
        except (PowerPointNotFoundError, SlideSplitError, ConversionCancelledError):
            raise
        except Exception as exc:
            raise SlideSplitError(
                f"PowerPoint 슬라이드 분해 및 PDF 내보내기 중 오류가 발생했습니다: {exc}"
            ) from exc
        finally:
            if pres is not None:
                try:
                    pres.Saved = _MSO_TRUE
                    pres.Close()
                except Exception:
                    pass
                pres = None
            gc.collect()
            if app is not None and not was_running:
                try:
                    if int(app.Presentations.Count) == 0:
                        app.Quit()
                except Exception:
                    pass
            app = None
            gc.collect()
            if com_initialized:
                pythoncom.CoUninitialize()
