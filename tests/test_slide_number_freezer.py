"""OOXML 슬라이드 번호 고정 전처리기 단위 테스트."""

from __future__ import annotations

from pathlib import Path
import zipfile

from lxml import etree
import pytest

from animpdf.slide_number_freezer import freeze_slide_numbers_in_pptx

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _build_minimal_pptx(
    dest: Path,
    *,
    first_slide_num: int = 1,
    slides_xml: list[tuple[str, str, str]],
    layout_xml: str,
    layout_rels_xml: str,
    master_xml: str,
    master_rels_xml: str | None = None,
) -> None:
    """테스트용 최소 OOXML .pptx ZIP 파일을 생성한다."""
    sld_id_entries = "\n".join(
        f'<p:sldId id="{256 + idx}" r:id="rId{idx + 1}"/>'
        for idx in range(len(slides_xml))
    )
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:presentation xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}" '
        f'firstSlideNum="{first_slide_num}">'
        f"<p:sldIdLst>{sld_id_entries}</p:sldIdLst>"
        "</p:presentation>"
    )
    pres_rels_entries = "\n".join(
        f'<Relationship Id="rId{idx + 1}" '
        f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
        f'Target="slides/{name}"/>'
        for idx, (name, _, _) in enumerate(slides_xml)
    )
    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{pres_rels_entries}"
        "</Relationships>"
    )

    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels_xml)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        if master_rels_xml is not None:
            zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels_xml)
        for name, s_xml, s_rels in slides_xml:
            zf.writestr(f"ppt/slides/{name}", s_xml)
            zf.writestr(f"ppt/slides/_rels/{name}.rels", s_rels)


@pytest.mark.unit
class TestSlideNumberFreezer:
    """원본 슬라이드 번호 고정 로직 단위 검증."""

    def test_freezes_slide_and_mixed_fields_respecting_first_slide_num(
        self,
        tmp_path: Path,
    ) -> None:
        """슬라이드 내 sldNum 개체 틀 및 혼합 텍스트 필드가 firstSlideNum 기준으로 고정되어야 한다."""
        pptx_path = tmp_path / "sample.pptx"
        slide_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
            'Target="../slideLayouts/slideLayout1.xml"/>'
            "</Relationships>"
        )
        slide1 = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "<p:sp>"
            '<p:nvSpPr><p:cNvPr id="2" name="Slide Number"/><p:cNvSpPr/>'
            '<p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>'
            "<p:spPr/>"
            "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
            '<a:fld id="{1}" type="slidenum"><a:rPr sz="1400"/><a:t>5</a:t></a:fld>'
            "</a:p></p:txBody></p:sp>"
            "</p:spTree></p:cSld></p:sld>"
        )
        slide2 = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "<p:sp>"
            '<p:nvSpPr><p:cNvPr id="3" name="Custom Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr/>"
            "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
            "<a:r><a:t>Page </a:t></a:r>"
            '<a:fld id="{2}" type="slidenum"><a:rPr b="1"/><a:t>99</a:t></a:fld>'
            "<a:r><a:t> end</a:t></a:r>"
            "</a:p></p:txBody></p:sp>"
            "</p:spTree></p:cSld></p:sld>"
        )
        empty_layout = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldLayout xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "</p:spTree></p:cSld></p:sldLayout>"
        )
        layout_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
            'Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        )
        empty_master = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldMaster xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "</p:spTree></p:cSld></p:sldMaster>"
        )

        _build_minimal_pptx(
            pptx_path,
            first_slide_num=5,
            slides_xml=[
                ("slide1.xml", slide1, slide_rels),
                ("slide2.xml", slide2, slide_rels),
            ],
            layout_xml=empty_layout,
            layout_rels_xml=layout_rels,
            master_xml=empty_master,
        )

        assert freeze_slide_numbers_in_pptx(pptx_path) is True

        with zipfile.ZipFile(pptx_path, "r") as zf:
            s1_root = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
            s2_root = etree.fromstring(zf.read("ppt/slides/slide2.xml"))

        assert s1_root.findall(f".//{{{_A_NS}}}fld") == []
        assert s2_root.findall(f".//{{{_A_NS}}}fld") == []
        assert [t.text for t in s1_root.findall(f".//{{{_A_NS}}}t")] == ["5"]
        assert s1_root.find(f".//{{{_A_NS}}}rPr").get("sz") == "1400"
        assert [t.text for t in s2_root.findall(f".//{{{_A_NS}}}t")] == ["Page ", "6", " end"]

    def test_materializes_layout_and_master_non_placeholder_shapes_and_respects_show_master_sp(
        self,
        tmp_path: Path,
    ) -> None:
        """레이아웃/마스터의 비-개체틀 슬라이드 번호 도형은 표시 슬라이드로 복사·고정되고 숨김 슬라이드에는 복사되지 않아야 한다."""
        pptx_path = tmp_path / "layout_num.pptx"
        slide_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
            'Target="../slideLayouts/slideLayout1.xml"/>'
            "</Relationships>"
        )
        slide1 = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Content"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>'
            "</p:spTree></p:cSld></p:sld>"
        )
        slide2_hide_bg = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}" showMasterSp="0">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "</p:spTree></p:cSld></p:sld>"
        )
        layout_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldLayout xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "<p:sp>"
            '<p:nvSpPr><p:cNvPr id="2" name="LayoutFooter"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            "<p:spPr/>"
            "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
            '<a:fld id="{3}" type="slidenum"><a:rPr><a:hlinkClick r:id="rId9"/></a:rPr><a:t>1</a:t></a:fld>'
            "</a:p></p:txBody></p:sp>"
            "<p:sp>"
            '<p:nvSpPr><p:cNvPr id="3" name="PlaceholderSldNum"/><p:cNvSpPr/>'
            '<p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>'
            "<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
            '<a:fld id="{4}" type="slidenum"><a:t>1</a:t></a:fld>'
            "</a:p></p:txBody></p:sp>"
            "</p:spTree></p:cSld></p:sldLayout>"
        )
        layout_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
            'Target="../slideMasters/slideMaster1.xml"/>'
            '<Relationship Id="rId9" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            'Target="https://example.com" TargetMode="External"/>'
            "</Relationships>"
        )
        master_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldMaster xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "</p:spTree></p:cSld></p:sldMaster>"
        )

        _build_minimal_pptx(
            pptx_path,
            slides_xml=[
                ("slide1.xml", slide1, slide_rels),
                ("slide2.xml", slide2_hide_bg, slide_rels),
            ],
            layout_xml=layout_xml,
            layout_rels_xml=layout_rels,
            master_xml=master_xml,
        )

        assert freeze_slide_numbers_in_pptx(pptx_path) is True

        with zipfile.ZipFile(pptx_path, "r") as zf:
            s1_root = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
            s2_root = etree.fromstring(zf.read("ppt/slides/slide2.xml"))
            s1_rels = etree.fromstring(zf.read("ppt/slides/_rels/slide1.xml.rels"))
            layout_after = etree.fromstring(zf.read("ppt/slideLayouts/slideLayout1.xml"))

        # slide1은 레이아웃 비-개체틀 도형을 배경(id=2 Content 앞)으로 복사하고 번호 '1'을 고정해야 함
        s1_shapes = s1_root.findall(f"{{{_P_NS}}}cSld/{{{_P_NS}}}spTree/{{{_P_NS}}}sp")
        assert len(s1_shapes) == 2
        assert s1_shapes[0].find(f".//{{{_P_NS}}}cNvPr").get("name") == "LayoutFooter"
        assert s1_shapes[0].find(f".//{{{_P_NS}}}cNvPr").get("id") == "3"
        assert [t.text for t in s1_shapes[0].findall(f".//{{{_A_NS}}}t")] == ["1"]
        copied_hlink_rid = s1_shapes[0].find(f".//{{{_A_NS}}}hlinkClick").get(f"{{{_R_NS}}}id")
        assert any(
            rel.get("Id") == copied_hlink_rid and rel.get("Target") == "https://example.com"
            for rel in s1_rels
        )

        # showMasterSp="0"인 slide2는 복사되지 않아야 함
        assert s2_root.findall(f"{{{_P_NS}}}cSld/{{{_P_NS}}}spTree/{{{_P_NS}}}sp") == []

        # 레이아웃에서는 비-개체틀 LayoutFooter만 제거되고 sldNum 개체 틀은 유지되어야 함
        layout_names = [
            el.get("name")
            for el in layout_after.findall(f"{{{_P_NS}}}cSld/{{{_P_NS}}}spTree/{{{_P_NS}}}sp//{{{_P_NS}}}cNvPr")
        ]
        assert layout_names == ["PlaceholderSldNum"]

    def test_returns_false_when_no_slidenum_fields_exist(self, tmp_path: Path) -> None:
        """슬라이드 번호 필드가 없으면 파일을 재작성하지 않고 False를 반환해야 한다."""
        pptx_path = tmp_path / "plain.pptx"
        slide_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
            'Target="../slideLayouts/slideLayout1.xml"/>'
            "</Relationships>"
        )
        plain_slide = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "</p:spTree></p:cSld></p:sld>"
        )
        empty_layout = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldLayout xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "</p:spTree></p:cSld></p:sldLayout>"
        )
        layout_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
            'Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        )
        empty_master = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldMaster xmlns:a="{_A_NS}" xmlns:r="{_R_NS}" xmlns:p="{_P_NS}">'
            "<p:cSld><p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            "<p:grpSpPr/>"
            "</p:spTree></p:cSld></p:sldMaster>"
        )
        _build_minimal_pptx(
            pptx_path,
            slides_xml=[("slide1.xml", plain_slide, slide_rels)],
            layout_xml=empty_layout,
            layout_rels_xml=layout_rels,
            master_xml=empty_master,
        )
        assert freeze_slide_numbers_in_pptx(pptx_path) is False
