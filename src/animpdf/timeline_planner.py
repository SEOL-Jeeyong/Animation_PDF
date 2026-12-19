"""순수 파이썬 기반 PowerPoint 타임라인 단계 분할(Build-Split) 상태 계산기."""

from __future__ import annotations

from animpdf.models import (
    EffectDescriptor,
    EffectKind,
    ShapeDescriptor,
    SlideStepPlan,
    StepSnapshot,
    TriggerKind,
)


def _compute_initial_visibility(
    shapes: list[ShapeDescriptor],
    effects: list[EffectDescriptor],
) -> tuple[dict[int, bool], dict[int, dict[int, bool]]]:
    """모든 효과가 실행되기 전(T=0) 각 도형과 문단의 초기 가시성을 계산한다."""
    shape_vis: dict[int, bool] = {sh.shape_id: sh.initially_visible for sh in shapes}
    para_vis: dict[int, dict[int, bool]] = {
        sh.shape_id: {p_idx: True for p_idx in range(1, sh.paragraph_count + 1)}
        for sh in shapes
    }

    seen_shape_first: set[int] = set()
    seen_para_first: set[tuple[int, int]] = set()

    for eff in effects:
        if eff.kind not in (EffectKind.ENTRANCE, EffectKind.EXIT):
            continue

        if eff.paragraph <= 0:
            if eff.shape_id not in seen_shape_first:
                seen_shape_first.add(eff.shape_id)
                shape_vis[eff.shape_id] = eff.kind != EffectKind.ENTRANCE
        else:
            key = (eff.shape_id, eff.paragraph)
            if key not in seen_para_first:
                seen_para_first.add(key)
                para_map = para_vis.setdefault(eff.shape_id, {})
                para_map[eff.paragraph] = eff.kind != EffectKind.ENTRANCE

    return shape_vis, para_vis


def _apply_effect_group(
    shape_vis: dict[int, bool],
    para_vis: dict[int, dict[int, bool]],
    group: list[EffectDescriptor],
) -> tuple[dict[int, bool], dict[int, dict[int, bool]]]:
    """불변성을 유지하며 효과 묶음(클릭 1회 분량)을 적용한 새 가시성 사전을 반환한다."""
    next_shape_vis = dict(shape_vis)
    next_para_vis = {sid: dict(pmap) for sid, pmap in para_vis.items()}

    for eff in group:
        if eff.kind == EffectKind.ENTRANCE:
            if eff.paragraph <= 0:
                next_shape_vis[eff.shape_id] = True
            else:
                next_shape_vis[eff.shape_id] = True
                next_para_vis.setdefault(eff.shape_id, {})[eff.paragraph] = True
        elif eff.kind == EffectKind.EXIT:
            if eff.paragraph <= 0:
                next_shape_vis[eff.shape_id] = False
            else:
                next_para_vis.setdefault(eff.shape_id, {})[eff.paragraph] = False

    return next_shape_vis, next_para_vis


def _collect_motion_warnings(slide_number: int, effects: list[EffectDescriptor]) -> tuple[str, ...]:
    """이동 경로(Motion Path) 효과에 대한 안전 폴백 안내 메시지를 수집한다."""
    warnings: list[str] = []
    seen_ids: set[int] = set()
    for eff in effects:
        if eff.kind == EffectKind.MOTION_PATH and eff.shape_id not in seen_ids:
            seen_ids.add(eff.shape_id)
            warnings.append(
                f"슬라이드 {slide_number}: 이동 경로(Motion Path) 애니메이션(도형 ID {eff.shape_id})은 "
                "원본 좌표를 유지하는 안전 폴백으로 처리되었습니다."
            )
    return tuple(warnings)


def _partition_effects_by_click(
    effects: list[EffectDescriptor],
) -> tuple[list[EffectDescriptor], list[list[EffectDescriptor]]]:
    """첫 OnClick 이전 자동 효과 목록과 클릭별 효과 그룹 목록으로 분할한다."""
    before_click: list[EffectDescriptor] = []
    click_groups: list[list[EffectDescriptor]] = []

    for eff in effects:
        if eff.trigger == TriggerKind.ON_CLICK:
            click_groups.append([eff])
        elif not click_groups:
            before_click.append(eff)
        else:
            click_groups[-1].append(eff)

    return before_click, click_groups


def build_slide_plan(
    slide_number: int,
    shapes: list[ShapeDescriptor],
    effects: list[EffectDescriptor],
) -> SlideStepPlan:
    """단일 슬라이드의 도형 및 타임라인 효과 목록으로부터 단계별 스냅샷 계획을 생성한다."""
    shape_vis, para_vis = _compute_initial_visibility(shapes, effects)
    warnings = _collect_motion_warnings(slide_number, effects)

    if not effects:
        base = StepSnapshot(step_index=0, shape_visibility=shape_vis, paragraph_visibility=para_vis)
        return SlideStepPlan(slide_number=slide_number, steps=(base,), warnings=warnings)

    before_click, click_groups = _partition_effects_by_click(effects)
    cur_shape, cur_para = _apply_effect_group(shape_vis, para_vis, before_click)
    snapshots = [StepSnapshot(step_index=0, shape_visibility=cur_shape, paragraph_visibility=cur_para)]

    for idx, group in enumerate(click_groups, start=1):
        cur_shape, cur_para = _apply_effect_group(cur_shape, cur_para, group)
        snapshots.append(
            StepSnapshot(step_index=idx, shape_visibility=cur_shape, paragraph_visibility=cur_para)
        )

    return SlideStepPlan(
        slide_number=slide_number,
        steps=tuple(snapshots),
        warnings=warnings,
    )
