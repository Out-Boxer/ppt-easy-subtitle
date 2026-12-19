import copy
import math
import re
from os import PathLike
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Pt

DEFAULT_FONT_PT = 28.0
MIN_FONT_PT = 20
MAX_FONT_PT = 64
DEFAULT_FONT_NAME = "KoPub돋움체 Bold"
MAX_HEIGHT_PADDING_LINES = 3
MAX_SUBTITLE_LINES = 3

# splitlines()가 인식하는 줄바꿈 중 LF 이외의 구분자. CRLF는 한 번만 바꾼다.
_NON_LF_LINE_BREAKS = re.compile(r"\r\n?|[\v\f\x1c-\x1e\x85\u2028\u2029]")


def validate_subtitle_numeric_options(font_size_pt=None, height_padding_lines=0.0):
    if font_size_pt is not None:
        if not math.isfinite(font_size_pt):
            raise ValueError("폰트 크기에 NaN이나 무한대를 사용할 수 없습니다.")
        if not MIN_FONT_PT <= font_size_pt <= MAX_FONT_PT:
            raise ValueError(f"폰트 크기는 {MIN_FONT_PT}~{MAX_FONT_PT}pt 범위로 입력하세요.")
    if not math.isfinite(height_padding_lines):
        raise ValueError("자막 하단 여백에 NaN이나 무한대를 사용할 수 없습니다.")
    if not 0 <= height_padding_lines <= MAX_HEIGHT_PADDING_LINES:
        raise ValueError(f"자막 하단 여백은 0~{MAX_HEIGHT_PADDING_LINES}줄 범위로 입력하세요.")


def validate_output_path(template_path, output_path):
    if isinstance(template_path, (str, PathLike)) and isinstance(output_path, (str, PathLike)):
        template = Path(template_path)
        output = Path(output_path)
        try:
            same_file = template.samefile(output)
        except FileNotFoundError:
            # 새 결과 파일은 아직 파일 식별자가 없으므로 경로를 비교한다.
            same_file = template.resolve() == output.resolve()
    else:
        # 메모리에서 PPT를 생성할 때는 입출력 스트림을 구분한다.
        same_file = template_path is output_path

    if same_file:
        raise ValueError("원본 템플릿 파일을 덮어쓸 수 없습니다.\n다른 파일 이름이나 저장 위치를 선택하세요.")


def get_slide_count(template_path: str) -> int:
    prs = Presentation(template_path)
    return len(prs.slides)


def normalize_subtitle_line_breaks(text: str) -> str:
    return _NON_LF_LINE_BREAKS.sub("\n", str(text))


def get_subtitle_line_count(text: str) -> int:
    return normalize_subtitle_line_breaks(text).count("\n") + 1


def _validated_line_count(text: str, slide_no=None) -> int:
    line_count = get_subtitle_line_count(text)
    if line_count > MAX_SUBTITLE_LINES:
        prefix = f"슬라이드 {slide_no}의 " if slide_no is not None else ""
        raise ValueError(f"{prefix}자막은 최대 {MAX_SUBTITLE_LINES}줄까지만 입력할 수 있습니다.")
    return line_count


def _get_first_font_size_pt(shape) -> float:
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run.font.size is not None:
                return run.font.size.pt
    return DEFAULT_FONT_PT


def _build_subtitle_layout(back_shape, front_shape, font_size_pt, extra_lines):
    """줄 수별로 공통 높이와 앞뒤 상자 각각의 하단을 유지하는 위치를 구한다."""
    heights = {lines: 0 for lines in range(1, MAX_SUBTITLE_LINES + 1)}
    bottoms = []
    for shape in (back_shape, front_shape):
        frame = shape.text_frame
        margins = int(frame.margin_top or 0) + int(frame.margin_bottom or 0)
        height = int(shape.height)
        bottoms.append(shape.top + height)
        content_height = max(1, height - margins)
        template_lines = get_subtitle_line_count(shape.text)
        template_size = _get_first_font_size_pt(shape)
        scale = font_size_pt / template_size if font_size_pt is not None else 1.0

        for lines in heights:
            scaled = content_height * (lines + extra_lines) / template_lines * scale
            heights[lines] = max(heights[lines], round(scaled) + margins)

    back_bottom, front_bottom = bottoms
    return {
        lines: (height, back_bottom - height, front_bottom - height)
        for lines, height in heights.items()
    }


def _validate_subtitle_top(layout, slide_no):
    _, back_top, front_top = layout
    if back_top < 0 or front_top < 0:
        raise ValueError(
            f"{slide_no}번 슬라이드의 자막이 화면 상단을 벗어납니다.\n"
            "글꼴 크기 또는 자막 하단 여백을 줄여 주세요."
        )


def _apply_fixed_font_name_to_run(run):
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
    new_text = normalize_subtitle_line_breaks(new_text)
    tf = shape.text_frame
    paragraphs = tf.paragraphs
    if not paragraphs:
        tf.text = new_text
        return

    new_lines = new_text.split("\n")

    first_run = None
    for p in paragraphs:
        if p.runs:
            first_run = p.runs[0]
            break

    if first_run is None:
        tf.text = new_text
        return

    style_xml = first_run._r.rPr
    tf.clear()

    for i, line in enumerate(new_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()

        p.alignment = paragraphs[0].alignment
        p.level = paragraphs[0].level
        p.line_spacing = paragraphs[0].line_spacing

        r = p.add_run()
        r.text = line

        if style_xml is not None:
            r._r.insert(0, copy.deepcopy(style_xml))

        if font_size_pt is not None:
            r.font.size = Pt(font_size_pt)

        _apply_fixed_font_name_to_run(r)


def _get_text_shapes_for_subtitle(slide):
    """일반 도형과 자리표시자는 건너뛰고 첫 두 텍스트 상자를 찾는다."""
    text_boxes = (
        shape for shape in slide.shapes
        if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.TEXT_BOX
    )
    return next(text_boxes, None), next(text_boxes, None)


def _position_subtitle_box(shape, position, slide_width):
    frame = shape.text_frame
    alignment = PP_ALIGN.LEFT
    if position == "center":
        # 글자 길이에 따라 상자가 늘어나거나 줄이 추가돼도 중심이 달라지지 않도록 고정한다.
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.word_wrap = False
        frame.margin_right = frame.margin_left
        shape.left = (slide_width - shape.width) // 2
        alignment = PP_ALIGN.CENTER
    for paragraph in frame.paragraphs:
        paragraph.alignment = alignment


def _apply_subtitle_to_slide(
    slide,
    subtitle_text: str,
    font_size_pt=None,
    auto_height: bool = True,
    height_padding_lines: float = 0.0,
    *,
    layout_by_lines=None,
    numeric_options_validated: bool = False,
    validated_line_count=None,
    slide_no=1,
    subtitle_position=None,
    slide_width=None,
):
    if not numeric_options_validated:
        validate_subtitle_numeric_options(font_size_pt, height_padding_lines)

    if validated_line_count is None:
        validated_line_count = _validated_line_count(subtitle_text)

    back_shape, front_shape = _get_text_shapes_for_subtitle(slide)
    if back_shape is None or front_shape is None:
        return False

    if auto_height:
        if not layout_by_lines:
            layout_by_lines = _build_subtitle_layout(
                back_shape, front_shape, font_size_pt, height_padding_lines,
            )
            _validate_subtitle_top(layout_by_lines[validated_line_count], slide_no)
        new_height, back_top, front_top = layout_by_lines[validated_line_count]

    for shape in (back_shape, front_shape):
        replace_text_keep_style(shape, subtitle_text, font_size_pt=font_size_pt)
        if subtitle_position is not None:
            _position_subtitle_box(shape, subtitle_position, slide_width)

    if auto_height:
        back_shape.top = Emu(back_top)
        front_shape.top = Emu(front_top)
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
        if getattr(shape, "is_placeholder", False):
            sp = shape._element
            sp.getparent().remove(sp)

    # 배경 복사
    _copy_background(source_slide, new_slide)

    # 도형/텍스트 박스 복사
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
    subtitle_position=None,
):
    """자막 위치는 left, center 중에서 선택하며 생략하면 템플릿 정렬을 유지한다."""
    if subtitle_position not in (None, "left", "center"):
        raise ValueError("자막 위치는 좌측 또는 중앙을 선택하세요.")
    validate_subtitle_numeric_options(font_size_pt, height_padding_lines)
    if subtitles_by_slide is None:
        subtitles_by_slide = {}

    # 템플릿을 열기 전에 자막을 검사하고, 높이 계산에 쓸 줄 수를 보관한다.
    prepared_subtitles = {}
    for slide_no, value in subtitles_by_slide.items():
        if not isinstance(slide_no, int) or slide_no < 1 or value is None:
            continue
        text = str(value)
        prepared_subtitles[slide_no] = (text, _validated_line_count(text, slide_no))

    prs = Presentation(template_path)
    template_slide_count = len(prs.slides)

    if template_slide_count == 0:
        raise ValueError("템플릿 PPT에 슬라이드가 없습니다.")

    if template_slide_count != 1:
        raise ValueError(
            f"템플릿 PPT는 슬라이드가 1개인 파일만 사용할 수 있습니다. 현재 템플릿 슬라이드 수: {template_slide_count}"
        )

    slide_keys = (int(k) for k in subtitles_by_slide if isinstance(k, int) or str(k).isdigit())
    last_slide_no = max(slide_keys, default=1)
    source_slide = prs.slides[0]
    layout_by_lines = None
    if auto_height and last_slide_no > 1:
        back, front = _get_text_shapes_for_subtitle(source_slide)
        if back is not None and front is not None:
            layout_by_lines = _build_subtitle_layout(back, front, font_size_pt, height_padding_lines)
            for slide_no in range(1, last_slide_no + 1):
                _, line_count = prepared_subtitles.get(slide_no, ("", 1))
                _validate_subtitle_top(layout_by_lines[line_count], slide_no)

    for _ in range(1, last_slide_no):
        clone_slide(prs, source_slide)

    processed_count = 0
    slide_width = prs.slide_width

    for slide_index, slide in enumerate(prs.slides, start=1):
        subtitle_text, line_count = prepared_subtitles.get(slide_index, ("", 1))

        applied = _apply_subtitle_to_slide(
            slide=slide,
            subtitle_text=subtitle_text,
            font_size_pt=font_size_pt,
            auto_height=auto_height,
            height_padding_lines=height_padding_lines,
            layout_by_lines=layout_by_lines,
            numeric_options_validated=True,
            validated_line_count=line_count,
            slide_no=slide_index,
            subtitle_position=subtitle_position,
            slide_width=slide_width,
        )
        if applied:
            processed_count += 1

    if processed_count == 0:
        raise ValueError("자막 박스 2개 이상이 있는 슬라이드를 찾지 못했습니다.")

    validate_output_path(template_path, output_path)
    prs.save(output_path)
    return {
        "output_path": output_path,
        "processed_slide_count": processed_count,
        "total_slide_count": len(prs.slides),
        "template_slide_count": template_slide_count,
    }
