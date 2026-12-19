"""원본 PowerPoint 슬라이드 번호(<a:fld type="slidenum">)를 단계 분할 복제 전에 고정하는 OOXML 전처리기."""

from __future__ import annotations

from copy import deepcopy
import logging
import posixpath
from pathlib import Path
import tempfile
import zipfile

from lxml import etree

logger = logging.getLogger(__name__)

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

_SLIDE_LAYOUT_REL_SUFFIX = "/slideLayout"
_SLIDE_MASTER_REL_SUFFIX = "/slideMaster"
_SLIDE_XML_IGNORE_TAGS = frozenset({f"{{{_P_NS}}}nvGrpSpPr", f"{{{_P_NS}}}grpSpPr"})


def _norm_zip_path(base_file: str, target: str) -> str:
    """OOXML 관계 Target 경로를 ZIP 내부 정규 경로로 변환한다."""
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    base_dir = posixpath.dirname(base_file)
    joined = posixpath.join(base_dir, target) if base_dir else target
    return posixpath.normpath(joined)


def _rels_path_for(part_path: str) -> str:
    """파트 파일 경로에 대응하는 .rels 파일 경로를 반환한다."""
    dirname = posixpath.dirname(part_path)
    basename = posixpath.basename(part_path)
    return f"{dirname}/_rels/{basename}.rels" if dirname else f"_rels/{basename}.rels"


def _relative_target(from_part: str, to_part: str) -> str:
    """기준 파트 디렉터리에서 대상 파트까지의 상대 POSIX 경로를 계산한다."""
    from_dir = posixpath.dirname(from_part) or "."
    return posixpath.relpath(to_part, from_dir).replace("\\", "/")


def _is_true_attr(val: str | None, default: bool = True) -> bool:
    """OOXML 불리언 문자열 속성('0', '1', 'false', 'true')을 해석한다."""
    if val is None:
        return default
    return val.strip().lower() not in ("0", "false")


def _is_slidenum_field(elem: etree._Element) -> bool:
    """요소가 OOXML 슬라이드 번호 필드(<a:fld type="slidenum">)인지 판별한다."""
    return elem.tag == f"{{{_A_NS}}}fld" and (elem.get("type") or "").strip().lower() == "slidenum"


def _contains_slidenum_field(elem: etree._Element) -> bool:
    """요소 또는 하위 트리에 슬라이드 번호 필드가 포함되어 있는지 확인한다."""
    return any(_is_slidenum_field(node) for node in elem.iter(f"{{{_A_NS}}}fld"))


def _is_placeholder_shape(elem: etree._Element) -> bool:
    """도형이 개체 틀(<p:ph>)인지 여부를 반환한다."""
    return elem.find(f".//{{{_P_NS}}}ph") is not None


def _replace_slidenum_fields(root: etree._Element, slide_number_text: str) -> bool:
    """요소 트리 내 모든 슬라이드 번호 필드를 서식을 유지한 정적 텍스트 런(<a:r>)으로 치환한다."""
    changed = False
    for fld in list(root.iter(f"{{{_A_NS}}}fld")):
        if not _is_slidenum_field(fld):
            continue
        parent = fld.getparent()
        if parent is None:
            continue

        run_el = etree.Element(f"{{{_A_NS}}}r")
        rpr = fld.find(f"{{{_A_NS}}}rPr")
        if rpr is not None:
            run_el.append(deepcopy(rpr))
        t_el = etree.SubElement(run_el, f"{{{_A_NS}}}t")
        t_el.text = slide_number_text
        parent.replace(fld, run_el)
        changed = True
    return changed


def _collect_max_shape_id(slide_root: etree._Element) -> int:
    """슬라이드 내 모든 cNvPr id 중 최댓값을 반환한다."""
    max_id = 1
    for cnv in slide_root.iter(f"{{{_P_NS}}}cNvPr"):
        raw_id = cnv.get("id", "")
        if raw_id.isdigit():
            max_id = max(max_id, int(raw_id))
    return max_id


def _reassign_shape_ids(shape_elem: etree._Element, start_id: int) -> int:
    """복사된 도형 트리의 모든 cNvPr에 충돌 없는 새 ID를 부여하고 다음 가용 ID를 반환한다."""
    next_id = start_id
    for cnv in shape_elem.iter(f"{{{_P_NS}}}cNvPr"):
        cnv.set("id", str(next_id))
        next_id += 1
    return next_id


def _load_rels_map(
    zip_data: dict[str, bytes],
    part_path: str,
) -> tuple[etree._Element | None, dict[str, tuple[str, str, str | None]]]:
    """파트의 .rels XML 루트와 {rId: (Type, Target, TargetMode)} 맵을 반환한다."""
    rels_path = _rels_path_for(part_path)
    raw = zip_data.get(rels_path)
    if raw is None:
        return None, {}
    rels_root = etree.fromstring(raw)
    mapping: dict[str, tuple[str, str, str | None]] = {}
    for rel in rels_root:
        if rel.tag != f"{{{_REL_NS}}}Relationship":
            continue
        rid = rel.get("Id")
        if rid:
            mapping[rid] = (rel.get("Type", ""), rel.get("Target", ""), rel.get("TargetMode"))
    return rels_root, mapping


def _find_rel_target_by_suffix(
    rels_map: dict[str, tuple[str, str, str | None]],
    source_part: str,
    type_suffix: str,
) -> str | None:
    """관계 Type 접미사로 대상 파트 ZIP 경로를 조회한다."""
    for rel_type, target, target_mode in rels_map.values():
        if target_mode == "External":
            continue
        if rel_type.endswith(type_suffix) and target:
            return _norm_zip_path(source_part, target)
    return None


def _ensure_slide_rels_root(
    rels_roots: dict[str, etree._Element],
    slide_path: str,
) -> etree._Element:
    """슬라이드 .rels XML 루트를 반환하거나 없으면 새로 생성한다."""
    rels_path = _rels_path_for(slide_path)
    existing = rels_roots.get(rels_path)
    if existing is not None:
        return existing
    root = etree.Element(f"{{{_REL_NS}}}Relationships", nsmap={None: _REL_NS})
    rels_roots[rels_path] = root
    return root


def _remap_copied_shape_relationships(
    shape_elem: etree._Element,
    source_part: str,
    source_rels_map: dict[str, tuple[str, str, str | None]],
    slide_path: str,
    slide_rels_root: etree._Element,
) -> None:
    """레이아웃/마스터에서 복사한 도형이 참조하는 관계(r:*)를 슬라이드 .rels로 복제·재매핑한다."""
    if not source_rels_map:
        return

    existing_ids: set[str] = {
        rel.get("Id", "") for rel in slide_rels_root if rel.get("Id")
    }
    next_num = 1
    while f"rId{next_num}" in existing_ids:
        next_num += 1

    r_prefix = f"{{{_R_NS}}}"
    rid_cache: dict[str, str] = {}
    for node in shape_elem.iter():
        for attr_name, attr_val in list(node.attrib.items()):
            if not attr_name.startswith(r_prefix) or attr_val not in source_rels_map:
                continue
            if attr_val in rid_cache:
                node.set(attr_name, rid_cache[attr_val])
                continue

            rel_type, target, target_mode = source_rels_map[attr_val]
            new_rid = f"rId{next_num}"
            next_num += 1
            existing_ids.add(new_rid)

            new_rel = etree.SubElement(slide_rels_root, f"{{{_REL_NS}}}Relationship")
            new_rel.set("Id", new_rid)
            new_rel.set("Type", rel_type)
            if target_mode == "External":
                new_rel.set("Target", target)
                new_rel.set("TargetMode", "External")
            else:
                abs_target = _norm_zip_path(source_part, target)
                new_rel.set("Target", _relative_target(slide_path, abs_target))

            rid_cache[attr_val] = new_rid
            node.set(attr_name, new_rid)


def _find_sp_tree(root: etree._Element) -> etree._Element | None:
    """슬라이드/레이아웃/마스터 루트에서 <p:cSld>/<p:spTree> 요소를 찾는다."""
    return root.find(f"{{{_P_NS}}}cSld/{{{_P_NS}}}spTree")


def _extract_non_ph_slidenum_shapes(root: etree._Element) -> list[etree._Element]:
    """개체 틀이 아니면서 슬라이드 번호 필드를 포함한 최상위 도형 목록을 추출한다."""
    sp_tree = _find_sp_tree(root)
    if sp_tree is None:
        return []
    return [
        child
        for child in list(sp_tree)
        if child.tag not in _SLIDE_XML_IGNORE_TAGS
        and not _is_placeholder_shape(child)
        and _contains_slidenum_field(child)
    ]


def _insert_background_shapes(
    slide_root: etree._Element,
    shapes: list[etree._Element],
) -> None:
    """레이아웃/마스터에서 복사한 도형을 슬라이드 spTree 최하단(기존 도형 뒤)에 삽입한다."""
    sp_tree = _find_sp_tree(slide_root)
    if sp_tree is None or not shapes:
        return

    insert_idx = 0
    for idx, child in enumerate(sp_tree):
        if child.tag in _SLIDE_XML_IGNORE_TAGS:
            insert_idx = idx + 1
        else:
            break

    for offset, shape in enumerate(shapes):
        sp_tree.insert(insert_idx + offset, shape)


def _collect_ordered_slides(zip_data: dict[str, bytes]) -> list[tuple[int, str]]:
    """presentation.xml에서 (원본 슬라이드 번호, 슬라이드 XML ZIP 경로) 목록을 순서대로 추출한다."""
    pres_raw = zip_data.get("ppt/presentation.xml")
    if pres_raw is None:
        return []

    pres_root = etree.fromstring(pres_raw)
    try:
        first_slide_num = int(pres_root.get("firstSlideNum", "1"))
    except ValueError:
        first_slide_num = 1

    sld_id_lst = pres_root.find(f"{{{_P_NS}}}sldIdLst")
    if sld_id_lst is None:
        return []

    _, pres_rels_map = _load_rels_map(zip_data, "ppt/presentation.xml")
    ordered: list[tuple[int, str]] = []
    for idx, sld_id in enumerate(sld_id_lst):
        rid = sld_id.get(f"{{{_R_NS}}}id")
        if not rid or rid not in pres_rels_map:
            continue
        slide_part = _norm_zip_path("ppt/presentation.xml", pres_rels_map[rid][1])
        if slide_part in zip_data:
            ordered.append((first_slide_num + idx, slide_part))
    return ordered


def _clone_parent_slidenum_shapes(
    source_shapes: list[etree._Element],
    source_part: str,
    source_rels: dict[str, tuple[str, str, str | None]],
    slide_part: str,
    slide_no_str: str,
    slide_rels_root: etree._Element,
    next_id: int,
    removal_registry: dict[str, list[etree._Element]],
) -> tuple[list[etree._Element], int]:
    """부모(마스터/레이아웃)의 비-개체틀 슬라이드 번호 도형을 복제해 고정하고 원본 제거 대상에 등록한다."""
    cloned_list: list[etree._Element] = []
    registered = removal_registry.setdefault(source_part, [])
    for src_shape in source_shapes:
        cloned = deepcopy(src_shape)
        next_id = _reassign_shape_ids(cloned, next_id)
        _replace_slidenum_fields(cloned, slide_no_str)
        _remap_copied_shape_relationships(
            cloned, source_part, source_rels, slide_part, slide_rels_root
        )
        cloned_list.append(cloned)
        if src_shape not in registered:
            registered.append(src_shape)
    return cloned_list, next_id


def _write_updated_pptx(
    pptx_path: Path,
    zip_infos: list[zipfile.ZipInfo],
    zip_data: dict[str, bytes],
    serialized: dict[str, bytes],
) -> None:
    """수정된 XML 및 관계 파트를 임시 파일에 기록한 뒤 원본 사본과 원자적으로 교체한다."""
    with tempfile.NamedTemporaryFile(
        dir=pptx_path.parent,
        prefix=".animpdf_sn_",
        suffix=".pptx",
        delete=False,
    ) as tmp_fp:
        tmp_path = Path(tmp_fp.name)

    try:
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            written: set[str] = set()
            for info in zip_infos:
                payload = serialized.get(info.filename, zip_data[info.filename])
                zout.writestr(info.filename, payload)
                written.add(info.filename)
            for extra_path, extra_bytes in serialized.items():
                if extra_path not in written:
                    zout.writestr(extra_path, extra_bytes)
        tmp_path.replace(pptx_path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


def freeze_slide_numbers_in_pptx(pptx_path: Path) -> bool:
    """임시 .pptx 사본 내 모든 슬라이드 번호 필드를 원본 슬라이드 번호 문자열로 고정한다.

    Returns:
        파일 내용이 실제로 수정되었으면 True, 변경 사항이 없으면 False.
    """
    if not zipfile.is_zipfile(pptx_path):
        return False

    with zipfile.ZipFile(pptx_path, "r") as zin:
        zip_data = {info.filename: zin.read(info.filename) for info in zin.infolist()}
        zip_infos = zin.infolist()

    ordered_slides = _collect_ordered_slides(zip_data)
    if not ordered_slides:
        return False

    modified_xml: dict[str, etree._Element] = {}
    rels_roots: dict[str, etree._Element] = {}
    rels_maps: dict[str, dict[str, tuple[str, str, str | None]]] = {}

    def _get_xml(part_path: str) -> etree._Element | None:
        if part_path not in modified_xml:
            raw = zip_data.get(part_path)
            if raw is None:
                return None
            modified_xml[part_path] = etree.fromstring(raw)
        return modified_xml[part_path]

    def _get_rels(part_path: str) -> dict[str, tuple[str, str, str | None]]:
        if part_path not in rels_maps:
            rels_root, mapping = _load_rels_map(zip_data, part_path)
            if rels_root is not None:
                rels_roots[_rels_path_for(part_path)] = rels_root
            rels_maps[part_path] = mapping
        return rels_maps[part_path]

    any_changed = False
    shapes_to_remove: dict[str, list[etree._Element]] = {}

    for orig_slide_no, slide_part in ordered_slides:
        slide_root = _get_xml(slide_part)
        if slide_root is None:
            continue

        slide_no_str = str(orig_slide_no)
        if _replace_slidenum_fields(slide_root, slide_no_str):
            any_changed = True

        if not _is_true_attr(slide_root.get("showMasterSp"), default=True):
            continue

        layout_part = _find_rel_target_by_suffix(
            _get_rels(slide_part), slide_part, _SLIDE_LAYOUT_REL_SUFFIX
        )
        layout_root = _get_xml(layout_part) if layout_part else None
        if layout_part is None or layout_root is None:
            continue

        parent_sources: list[tuple[str, list[etree._Element]]] = []
        if _is_true_attr(layout_root.get("showMasterSp"), default=True):
            master_part = _find_rel_target_by_suffix(
                _get_rels(layout_part), layout_part, _SLIDE_MASTER_REL_SUFFIX
            )
            master_root = _get_xml(master_part) if master_part else None
            if master_part and master_root is not None:
                m_shapes = _extract_non_ph_slidenum_shapes(master_root)
                if m_shapes:
                    parent_sources.append((master_part, m_shapes))

        l_shapes = _extract_non_ph_slidenum_shapes(layout_root)
        if l_shapes:
            parent_sources.append((layout_part, l_shapes))

        if not parent_sources:
            continue

        next_id = _collect_max_shape_id(slide_root) + 1
        slide_rels_root = _ensure_slide_rels_root(rels_roots, slide_part)
        bg_shapes: list[etree._Element] = []
        for src_part, src_shapes in parent_sources:
            cloned_list, next_id = _clone_parent_slidenum_shapes(
                src_shapes,
                src_part,
                _get_rels(src_part),
                slide_part,
                slide_no_str,
                slide_rels_root,
                next_id,
                shapes_to_remove,
            )
            bg_shapes.extend(cloned_list)

        if bg_shapes:
            _insert_background_shapes(slide_root, bg_shapes)
            any_changed = True

    if not any_changed:
        return False

    for shape_list in shapes_to_remove.values():
        for shape_el in shape_list:
            parent = shape_el.getparent()
            if parent is not None:
                parent.remove(shape_el)

    serialized: dict[str, bytes] = {
        part: etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)
        for part, el in modified_xml.items()
    }
    for rels_path, rels_el in rels_roots.items():
        serialized[rels_path] = etree.tostring(
            rels_el, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    _write_updated_pptx(pptx_path, zip_infos, zip_data, serialized)
    return True
