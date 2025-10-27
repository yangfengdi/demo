"""Demo script that generates an animated PowerPoint deck using python-pptx.

The script demonstrates how to create appear animations for different types of
objects (text boxes, individual text paragraphs, pictures, and auto-shapes).

The stock python-pptx API does not currently expose animation helpers, so the
script injects the required OOXML fragments directly into the slide XML.  It is
intended to be run in a macOS (or any POSIX) environment that has
``python-pptx`` installed.
"""

from __future__ import annotations

import base64
from io import BytesIO
from typing import Optional, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


class AnimationBuilder:
    """Utility to attach appear animations to shapes on a slide."""

    def __init__(self, slide):
        self._slide = slide
        self._next_id = 1
        self._main_sequence = self._initialise_timing_root()

    def _new_id(self) -> str:
        val = self._next_id
        self._next_id += 1
        return str(val)

    def _initialise_timing_root(self):
        slide_element = self._slide.part.element

        existing = slide_element.find(qn("p:timing"))
        if existing is not None:
            slide_element.remove(existing)

        timing = OxmlElement("p:timing")
        tn_lst = OxmlElement("p:tnLst")
        timing.append(tn_lst)

        par = OxmlElement("p:par")
        tn_lst.append(par)

        c_tn_root = OxmlElement("p:cTn")
        c_tn_root.set("id", self._new_id())
        c_tn_root.set("dur", "indefinite")
        c_tn_root.set("restart", "always")
        c_tn_root.set("fill", "hold")
        par.append(c_tn_root)

        st_cond_lst = OxmlElement("p:stCondLst")
        cond = OxmlElement("p:cond")
        cond.set("delay", "0")
        st_cond_lst.append(cond)
        c_tn_root.append(st_cond_lst)

        child_tn_lst = OxmlElement("p:childTnLst")
        c_tn_root.append(child_tn_lst)

        seq = OxmlElement("p:seq")
        seq.set("concurrent", "1")
        seq.set("nextAc", "seek")
        child_tn_lst.append(seq)

        seq_c_tn = OxmlElement("p:cTn")
        seq_c_tn.set("id", self._new_id())
        seq_c_tn.set("dur", "indefinite")
        seq_c_tn.set("restart", "whenNotActive")
        seq_c_tn.set("nodeType", "mainSeq")
        seq.append(seq_c_tn)

        seq_child = OxmlElement("p:childTnLst")
        seq_c_tn.append(seq_child)

        slide_element.append(timing)
        return seq_child

    def add_appear_animation(
        self,
        shape,
        delay: int = 0,
        paragraph_range: Optional[Tuple[int, int]] = None,
    ) -> None:
        par = OxmlElement("p:par")
        self._main_sequence.append(par)

        effect = OxmlElement("p:cTn")
        effect.set("id", self._new_id())
        effect.set("presetID", "1")  # Appear
        effect.set("presetClass", "entr")
        effect.set("presetSubtype", "0")
        effect.set("fill", "hold")
        par.append(effect)

        st_cond_lst = OxmlElement("p:stCondLst")
        cond = OxmlElement("p:cond")
        cond.set("delay", str(delay))
        st_cond_lst.append(cond)
        effect.append(st_cond_lst)

        effect_child = OxmlElement("p:childTnLst")
        effect.append(effect_child)

        set_elem = OxmlElement("p:set")
        effect_child.append(set_elem)

        c_bhvr = OxmlElement("p:cBhvr")
        c_bhvr.set("additive", "base")
        set_elem.append(c_bhvr)

        c_bhvr_tn = OxmlElement("p:cTn")
        c_bhvr_tn.set("id", self._new_id())
        c_bhvr_tn.set("dur", "1")
        c_bhvr_tn.set("fill", "hold")
        c_bhvr.append(c_bhvr_tn)

        st_cond_lst = OxmlElement("p:stCondLst")
        cond = OxmlElement("p:cond")
        cond.set("delay", "0")
        st_cond_lst.append(cond)
        c_bhvr_tn.append(st_cond_lst)

        c_bhvr_child = OxmlElement("p:childTnLst")
        c_bhvr_tn.append(c_bhvr_child)

        set_visibility = OxmlElement("p:set")
        c_bhvr_child.append(set_visibility)

        visibility_behavior = OxmlElement("p:cBhvr")
        set_visibility.append(visibility_behavior)

        tgt_el = OxmlElement("p:tgtEl")
        visibility_behavior.append(tgt_el)

        nsmap = {"p": shape.element.nsmap.get("p", "http://schemas.openxmlformats.org/presentationml/2006/main")}
        shape_id = shape.element.xpath("./p:nvSpPr/p:cNvPr/@id", namespaces=nsmap)
        if not shape_id:
            raise ValueError("Unable to resolve shape id for animation.")
        spid = shape_id[0]

        if paragraph_range is None:
            sp_tgt = OxmlElement("p:spTgt")
            sp_tgt.set("spid", spid)
            tgt_el.append(sp_tgt)
        else:
            sub_sp_tgt = OxmlElement("p:subSpTgt")
            sub_sp_tgt.set("spid", spid)
            p_rg = OxmlElement("p:pRg")
            p_rg.set("st", str(paragraph_range[0]))
            p_rg.set("end", str(paragraph_range[1]))
            sub_sp_tgt.append(p_rg)
            tgt_el.append(sub_sp_tgt)

        attr_name_lst = OxmlElement("p:attrNameLst")
        attr_name = OxmlElement("p:attrName")
        attr_name.text = "style.visibility"
        attr_name_lst.append(attr_name)
        visibility_behavior.append(attr_name_lst)

        to_val = OxmlElement("p:to")
        str_val = OxmlElement("p:strVal")
        str_val.set("val", "visible")
        to_val.append(str_val)
        set_visibility.append(to_val)


def _create_demo_image() -> BytesIO:
    """Return a very small in-memory PNG image used for the picture demo."""

    png_data = base64.b64decode(
        b"iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGMAAQAABQABDQottAAAAABJRU5ErkJggg=="
    )
    return BytesIO(png_data)


def build_demo_presentation() -> Presentation:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout

    title_box = slide.shapes.add_textbox(Inches(1.0), Inches(0.6), Inches(8.0), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "使用 python-pptx 创建动画"
    title_frame.paragraphs[0].font.size = Pt(36)

    body_box = slide.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(5.0), Inches(3.0))
    body_box.fill.background()
    body_frame = body_box.text_frame
    body_frame.word_wrap = True
    body_frame.text = "整体文本框以“出现”动画进入"
    for line in [
        "第二行独立出现",
        "第三行独立出现",
        "第四行独立出现",
    ]:
        paragraph = body_frame.add_paragraph()
        paragraph.text = line
        paragraph.level = 0

    img_stream = _create_demo_image()
    picture = slide.shapes.add_picture(img_stream, Inches(6.5), Inches(2.0), Inches(2.5), Inches(2.5))

    circle = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL, Inches(6.8), Inches(4.8), Inches(1.5), Inches(1.5)
    )
    circle.fill.solid()
    circle.fill.fore_color.rgb = RGBColor(0x36, 0x91, 0xC0)
    circle.line.color.rgb = RGBColor(0x21, 0x4F, 0x6E)

    builder = AnimationBuilder(slide)

    builder.add_appear_animation(title_box, delay=0)
    builder.add_appear_animation(body_box, delay=300)

    for idx in range(len(body_frame.paragraphs)):
        builder.add_appear_animation(body_box, delay=600 + idx * 200, paragraph_range=(idx, idx))

    builder.add_appear_animation(picture, delay=1600)
    builder.add_appear_animation(circle, delay=2000)

    return prs


def main(output_path: str = "animated_demo.pptx") -> None:
    presentation = build_demo_presentation()
    presentation.save(output_path)
    print(f"Demo presentation saved to {output_path}")


if __name__ == "__main__":
    main()
