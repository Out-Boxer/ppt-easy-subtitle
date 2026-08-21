import copy
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Pt

EMU_PER_PT = 12700

DEFAULT_MIN_HEIGHT = 954107
DEFAULT_FONT_PT = 28.0
DEFAULT_MARGIN_TOP_PT = 3.6
DEFAULT_MARGIN_BOTTOM_PT = 3.6
DEFAULT_LINE_SPACING = 1.0
DEFAULT_FONT_NAME = "KoPub돋움체 Bold"
MAX_SUBTITLE_LINES = 3


def get_slide_count(template_path: str) -> int:
    prs = Presentation(template_path)
    return len(prs.slides)


def get_subtitle_line_count(text: str) -> int:
    normalized_text = str(text).replace("\r\n", "\n").replace("\r", "\n")
    return normalized_text.count("\n") + 1


def estimate_textbox_height_emu(
    text: str,
    font_size_pt: float = DEFAULT_FONT_PT,
    margin_top_pt: float = DEFAULT_MARGIN_TOP_PT,
    margin_bottom_pt: float = DEFAULT_MARGIN_BOTTOM_PT,
    line_spacing: float = DEFAULT_LINE_SPACING,
    min_height_emu: int = DEFAULT_MIN_HEIGHT,
    extra_lines: float = 0.0,
) -> int:
    line_count = max(1, len(text.splitlines()))
    effective_lines = line_count + max(0.0, extra_lines)
    line_height_pt = font_size_pt * 1.28 * max(0.8, line_spacing)
    total_height_pt = (effective_lines * line_height_pt) + margin_top_pt + margin_bottom_pt
    height_emu = int(total_height_pt * EMU_PER_PT)
    return max(height_emu, min_height_emu)


def _get_first_font_size_pt(shape) -> float:
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run.font.size is not None:
                return run.font.size.pt
    return DEFAULT_FONT_PT


def _estimate_height_from_template(
    shape,
    target_line_count: int,
    font_size_pt=None,
    extra_lines: float = 0.0,
) -> int:
    text_frame = shape.text_frame
    margin_top = int(text_frame.margin_top or 0)
    margin_bottom = int(text_frame.margin_bottom or 0)
    margin_height = margin_top + margin_bottom
    template_content_height = max(1, int(shape.height) - margin_height)
    template_line_count = get_subtitle_line_count(shape.text)

    template_font_size_pt = _get_first_font_size_pt(shape)
    target_font_size_pt = font_size_pt if font_size_pt is not None else template_font_size_pt
    font_scale = target_font_size_pt / template_font_size_pt
    effective_line_count = target_line_count + max(0.0, extra_lines)

    content_height = (
        template_content_height
        * effective_line_count
        / template_line_count
        * font_scale
    )
    return round(content_height) + margin_height


def _apply_fixed_font_name_to_run(run):
    run.font.name = DEFAULT_FONT_NAME
    rPr = run._r.get_or_add_rPr()

    # 잘못된 사용자 정의 속성이 남아 있으면 제거
    rPr.attrib.pop("latin", None)
    rPr.attrib.pop("ea", None)

    # 한글은 a:ea 글꼴을 사용하므로 latin과 eastAsia를 모두 고정
    for font_tag in ("latin", "ea"):
        font_element = rPr.find(qn(f"a:{font_tag}"))
        if font_element is None:
            font_element = OxmlElement(f"a:{font_tag}")
            rPr.append(font_element)
        font_element.set("typeface", DEFAULT_FONT_NAME)



def replace_text_keep_style(shape, new_text: str, font_size_pt=None):
    tf = shape.text_frame
    paragraphs = list(tf.paragraphs)
    if not paragraphs:
        tf.text = new_text
        return

    new_lines = new_text.splitlines() or [""]

    first_run = None
    for p in paragraphs:
        if p.runs:
            first_run = p.runs[0]
            break

    if first_run is None:
        tf.text = new_text
        return

    style_xml = copy.deepcopy(first_run._r.rPr)
    tf.clear()

    for i, line in enumerate(new_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()

        try:
            p.alignment = paragraphs[0].alignment
        except Exception:
            pass
        try:
            p.level = paragraphs[0].level
        except Exception:
            pass
        try:
            p.line_spacing = paragraphs[0].line_spacing
        except Exception:
            pass

        r = p.add_run()
        r.text = line

        if r._r.rPr is not None:
            r._r.remove(r._r.rPr)
        r._r.insert(0, copy.deepcopy(style_xml))

        if font_size_pt is not None:
            try:
                r.font.size = Pt(font_size_pt)
            except Exception:
                pass

        _apply_fixed_font_name_to_run(r)


def _get_text_shapes_for_subtitle(slide):
    return [shape for shape in slide.shapes if hasattr(shape, "text_frame")]


def _apply_subtitle_to_slide(
    slide,
    subtitle_text: str,
    font_size_pt=None,
    auto_height: bool = True,
    height_padding_lines: float = 0.0,
):
    line_count = get_subtitle_line_count(subtitle_text)
    if line_count > MAX_SUBTITLE_LINES:
        raise ValueError(f"자막은 최대 {MAX_SUBTITLE_LINES}줄까지만 입력할 수 있습니다.")

    text_shapes = _get_text_shapes_for_subtitle(slide)

    if len(text_shapes) < 2:
        return False

    back_shape = text_shapes[0]
    front_shape = text_shapes[1]

    if auto_height:
        new_height = max(
            _estimate_height_from_template(
                back_shape,
                target_line_count=line_count,
                font_size_pt=font_size_pt,
                extra_lines=height_padding_lines,
            ),
            _estimate_height_from_template(
                front_shape,
                target_line_count=line_count,
                font_size_pt=font_size_pt,
                extra_lines=height_padding_lines,
            ),
        )
        back_bottom = back_shape.top + back_shape.height
        front_bottom = front_shape.top + front_shape.height

    replace_text_keep_style(back_shape, subtitle_text, font_size_pt=font_size_pt)
    replace_text_keep_style(front_shape, subtitle_text, font_size_pt=font_size_pt)

    if auto_height:
        back_shape.top = Emu(back_bottom - new_height)
        front_shape.top = Emu(front_bottom - new_height)
        back_shape.height = Emu(new_height)
        front_shape.height = Emu(new_height)

    return True


def _copy_background(source_slide, target_slide):
    source_cSld = source_slide._element.cSld
    target_cSld = target_slide._element.cSld

    if getattr(source_cSld, "bg", None) is not None:
        if getattr(target_cSld, "bg", None) is not None:
            target_cSld.remove(target_cSld.bg)
        target_cSld.insert(0, copy.deepcopy(source_cSld.bg))


def clone_slide(prs, source_slide):
    """
    source_slide를 최대한 비슷하게 복제한 새 슬라이드를 만듭니다.
    현재 템플릿처럼 텍스트 박스/도형/배경 중심 구성에서 안정적으로 동작합니다.
    """
    new_slide = prs.slides.add_slide(source_slide.slide_layout)

    # 새 슬라이드에 기본 placeholder가 있으면 제거
    for shape in list(new_slide.shapes):
        try:
            if getattr(shape, "is_placeholder", False):
                sp = shape._element
                sp.getparent().remove(sp)
        except Exception:
            pass

    # 배경 복사
    try:
        _copy_background(source_slide, new_slide)
    except Exception:
        pass

    # 도형/텍스트 박스 복사
    source_spTree = source_slide.shapes._spTree
    target_spTree = new_slide.shapes._spTree
    extLst = target_spTree.xpath("./p:extLst")
    insert_before = extLst[0] if extLst else None

    for shape in source_slide.shapes:
        if getattr(shape, "is_placeholder", False):
            continue
        new_el = copy.deepcopy(shape._element)
        if insert_before is not None:
            target_spTree.insert(target_spTree.index(insert_before), new_el)
        else:
            target_spTree.append(new_el)

    return new_slide


def create_ppt_from_template_per_slide(
    template_path: str,
    output_path: str,
    subtitles_by_slide: dict,
    font_size_pt=None,
    auto_height: bool = True,
    height_padding_lines: float = 0.0,
):
    prs = Presentation(template_path)
    template_slide_count = len(prs.slides)

    if template_slide_count == 0:
        raise ValueError("템플릿 PPT에 슬라이드가 없습니다.")

    if template_slide_count != 1:
        raise ValueError(
            f"템플릿 PPT는 슬라이드가 1개인 파일만 사용할 수 있습니다. 현재 템플릿 슬라이드 수: {template_slide_count}"
        )

    if subtitles_by_slide is None:
        subtitles_by_slide = {}

    slide_keys = [int(k) for k in subtitles_by_slide.keys() if isinstance(k, int) or str(k).isdigit()]
    requested_slide_count = max(slide_keys, default=0)
    target_slide_count = max(requested_slide_count, template_slide_count, 1)

    # 슬라이드가 1장만 필요한 경우에는 복제 로직을 타지 않도록 분리해서 안정성 확보
    if target_slide_count > 1 and target_slide_count > template_slide_count:
        source_slide = prs.slides[-1]
        for _ in range(target_slide_count - template_slide_count):
            clone_slide(prs, source_slide)

    processed_count = 0

    for slide_index, slide in enumerate(prs.slides, start=1):
        subtitle_text = subtitles_by_slide.get(slide_index, "")
        if subtitle_text is None:
            subtitle_text = ""
        subtitle_text = str(subtitle_text)

        applied = _apply_subtitle_to_slide(
            slide=slide,
            subtitle_text=subtitle_text,
            font_size_pt=font_size_pt,
            auto_height=auto_height,
            height_padding_lines=height_padding_lines,
        )
        if applied:
            processed_count += 1

    if processed_count == 0:
        raise ValueError("자막 박스 2개 이상이 있는 슬라이드를 찾지 못했습니다.")

    prs.save(output_path)
    return {
        "output_path": output_path,
        "processed_slide_count": processed_count,
        "total_slide_count": len(prs.slides),
        "template_slide_count": template_slide_count,
    }
