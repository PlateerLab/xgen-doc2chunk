"""
PPT Shape 처리 모듈

포함 함수:
- get_shape_position(): Shape의 위치 정보 반환
- is_picture_shape(): Shape이 이미지인지 확인
- process_image_shape(): 이미지 Shape 처리 및 로컬 저장
- process_shape(): Shape 하나를 SlideElement 로 (그룹은 안쪽까지)
- process_group_shape(): 그룹 Shape 처리 (중첩 그룹 포함)
- iter_leaf_shapes(): 그룹을 펼친 Shape 순회
"""
import logging
from typing import Any, Callable, Dict, Iterator, List, Optional, Tuple

from xgen_doc2chunk.core.functions.img_processor import ImageProcessor

from xgen_doc2chunk.core.processor.ppt_helper.ppt_constants import ElementType, SlideElement
from xgen_doc2chunk.core.processor.ppt_helper.ppt_bullet import extract_text_with_bullets
from xgen_doc2chunk.core.processor.ppt_helper.ppt_table import is_simple_table, extract_simple_table_as_text, convert_table_to_html

logger = logging.getLogger("document-processor")

# 그룹 중첩 상한. 손상되거나 악의적인 파일이 재귀 한도를 넘지 않게 한다.
MAX_GROUP_DEPTH = 32

Position = Tuple[int, int, int, int]


def _identity(position: Position) -> Position:
    return position


def get_shape_position(shape) -> Tuple[int, int, int, int]:
    """
    Shape의 위치 정보를 반환합니다.

    Args:
        shape: python-pptx Shape 객체

    Returns:
        (left, top, width, height) 튜플 (EMU 단위)
    """
    try:
        left = shape.left if hasattr(shape, 'left') and shape.left else 0
        top = shape.top if hasattr(shape, 'top') and shape.top else 0
        width = shape.width if hasattr(shape, 'width') and shape.width else 0
        height = shape.height if hasattr(shape, 'height') and shape.height else 0
        return (left, top, width, height)
    except Exception:
        return (0, 0, 0, 0)


def is_picture_shape(shape) -> bool:
    """
    Shape이 이미지인지 확인합니다.

    Args:
        shape: python-pptx Shape 객체

    Returns:
        이미지이면 True
    """
    # 방법 1: shape_type 확인
    try:
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        if hasattr(shape, 'shape_type') and shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return True
    except Exception:
        pass

    # 방법 2: image 속성 확인
    if hasattr(shape, 'image'):
        try:
            _ = shape.image
            return True
        except Exception:
            pass

    return False


def process_image_shape(
    shape,
    processed_images: set,
    image_processor: ImageProcessor
) -> Optional[str]:
    """
    이미지 Shape을 처리하고 로컬에 저장합니다.

    Args:
        shape: python-pptx Shape 객체 (이미지)
        processed_images: 이미 처리된 이미지 해시 집합
        image_processor: ImageProcessor 인스턴스

    Returns:
        이미지 태그 문자열 또는 None
    """

    try:
        if not hasattr(shape, 'image'):
            return None

        image = shape.image
        image_bytes = image.blob

        if not image_bytes:
            return None

        image_tag = image_processor.save_image(image_bytes, processed_images=processed_images)

        if image_tag:
            return f"\n{image_tag}\n"

        return None

    except Exception as e:
        logger.warning("Error processing image shape: %s", e)
        return None


def _group_child_transform(group_shape) -> Callable[[Position], Position]:
    """
    그룹 안 도형의 좌표를 그룹이 놓인 좌표계로 바꾸는 함수를 돌려줍니다.

    그룹 자식의 위치는 그룹의 자식 좌표계(chOff/chExt) 기준입니다. 그룹을 옮기거나
    크기를 바꾸면 슬라이드 좌표와 달라지므로 off/ext 로 옮겨야 슬라이드의 다른
    도형과 같은 기준으로 정렬됩니다. 정보가 없으면 그대로 둡니다.
    """
    try:
        xfrm = group_shape._element.grpSpPr.xfrm
        off, ext = xfrm.off, xfrm.ext
        ch_off, ch_ext = xfrm.chOff, xfrm.chExt
        if off is None or ext is None or ch_off is None or ch_ext is None:
            return _identity
        if not ch_ext.cx or not ch_ext.cy:
            return _identity
        scale_x = ext.cx / ch_ext.cx
        scale_y = ext.cy / ch_ext.cy
        off_x, off_y = off.x, off.y
        ch_x, ch_y = ch_off.x, ch_off.y
    except Exception:
        return _identity

    def to_parent(position: Position) -> Position:
        left, top, width, height = position
        return (
            int(round(off_x + (left - ch_x) * scale_x)),
            int(round(off_y + (top - ch_y) * scale_y)),
            int(round(width * scale_x)),
            int(round(height * scale_y)),
        )

    return to_parent


def _is_group(shape) -> bool:
    return hasattr(shape, "shapes")


def iter_leaf_shapes(shapes, depth: int = 0) -> Iterator[Any]:
    """
    그룹을 펼쳐 그룹이 아닌 도형을 문서 순서대로 돌려줍니다 (MAX_GROUP_DEPTH 까지).

    Args:
        shapes: slide.shapes 또는 group.shapes
    """
    for shape in shapes:
        if _is_group(shape):
            if depth >= MAX_GROUP_DEPTH:
                logger.warning("Group nesting deeper than %d skipped", MAX_GROUP_DEPTH)
                continue
            try:
                children = list(shape.shapes)
            except Exception as e:
                logger.warning("Error reading group shape: %s", e)
                continue
            yield from iter_leaf_shapes(children, depth + 1)
        else:
            yield shape


def process_shape(
    shape,
    processed_images: set,
    image_processor: ImageProcessor,
    chart_formatter: Optional[Callable[[Any], str]] = None,
    cell_fill: bool = False,
    to_slide: Callable[[Position], Position] = _identity,
    depth: int = 0,
) -> List[SlideElement]:
    """
    Shape 하나를 SlideElement 로 바꿉니다. 그룹이면 안쪽 도형까지 모두 처리합니다.

    Args:
        shape: python-pptx Shape 객체
        processed_images: 이미 처리된 이미지 해시 집합
        image_processor: ImageProcessor 인스턴스
        chart_formatter: 차트(python-pptx Chart)를 문자열로 바꾸는 함수. 없으면 차트는 건너뜀
        cell_fill: 표 셀 채우기 색을 data-fill 속성으로 남길지
        to_slide: 이 도형의 좌표를 슬라이드 좌표로 바꾸는 함수 (그룹 안 도형용)
        depth: 그룹 중첩 깊이 (슬라이드 바로 아래는 0)

    Returns:
        SlideElement 리스트 (위치는 슬라이드 좌표)
    """
    position = to_slide(get_shape_position(shape))
    shape_id = shape.shape_id if hasattr(shape, 'shape_id') else id(shape)

    def element(element_type: ElementType, content: str) -> List[SlideElement]:
        return [SlideElement(
            element_type=element_type,
            content=content,
            position=position,
            shape_id=shape_id
        )]

    if shape.has_table:
        # 단순 표(1xN, Nx1, 2x2 이하)는 텍스트로 처리
        if is_simple_table(shape.table):
            simple_text = extract_simple_table_as_text(shape.table)
            if simple_text:
                return element(ElementType.TEXT, simple_text)
        else:
            # 일반 표는 HTML로 처리
            table_html = convert_table_to_html(shape.table, cell_fill=cell_fill)
            if table_html:
                return element(ElementType.TABLE, table_html)
        return []

    if is_picture_shape(shape):
        image_tag = process_image_shape(shape, processed_images, image_processor)
        return element(ElementType.IMAGE, image_tag) if image_tag else []

    if shape.has_chart:
        chart_text = chart_formatter(shape.chart) if chart_formatter else ""
        return element(ElementType.CHART, chart_text) if chart_text else []

    # 텍스트 처리 - 목록 정보 포함
    if hasattr(shape, "text_frame") and shape.text_frame:
        text_content = extract_text_with_bullets(shape.text_frame)
        return element(ElementType.TEXT, text_content) if text_content else []

    # 기존 text 속성만 있는 경우 (폴백)
    if hasattr(shape, "text") and shape.text.strip():
        return element(ElementType.TEXT, shape.text.strip())

    if _is_group(shape):
        return process_group_shape(
            shape, processed_images, image_processor, chart_formatter,
            cell_fill=cell_fill, to_slide=to_slide, depth=depth + 1,
        )

    return []


def process_group_shape(
    group_shape,
    processed_images: set,
    image_processor: ImageProcessor,
    chart_formatter: Optional[Callable[[Any], str]] = None,
    cell_fill: bool = False,
    to_slide: Callable[[Position], Position] = _identity,
    depth: int = 1,
) -> List[SlideElement]:
    """
    그룹 Shape 내의 요소들을 처리합니다. 그룹 안의 그룹도 MAX_GROUP_DEPTH 까지 펼칩니다.

    도형 하나에서 난 오류는 그 도형만 건너뜁니다. 위치는 슬라이드 좌표로 바꿔
    그룹 밖 도형과 함께 정렬되게 합니다.

    Args:
        group_shape: python-pptx Group Shape 객체
        processed_images: 이미 처리된 이미지 해시 집합
        image_processor: ImageProcessor 인스턴스
        chart_formatter: 차트를 문자열로 바꾸는 함수 (process_shape 참고)
        cell_fill: 표 셀 채우기 색을 data-fill 속성으로 남길지
        to_slide: 그룹이 놓인 좌표계를 슬라이드 좌표로 바꾸는 함수
        depth: 이 그룹의 중첩 깊이 (슬라이드 바로 아래 그룹은 1)

    Returns:
        SlideElement 리스트
    """
    if depth > MAX_GROUP_DEPTH:
        logger.warning("Group nesting deeper than %d skipped", MAX_GROUP_DEPTH)
        return []

    try:
        children = list(group_shape.shapes)
    except Exception as e:
        logger.warning(f"Error processing group shape: {e}")
        return []

    inner = _group_child_transform(group_shape)

    def child_to_slide(position: Position) -> Position:
        return to_slide(inner(position))

    elements: List[SlideElement] = []
    for shape in children:
        try:
            elements.extend(process_shape(
                shape, processed_images, image_processor, chart_formatter,
                cell_fill=cell_fill, to_slide=child_to_slide, depth=depth,
            ))
        except Exception as e:
            logger.warning(f"Error processing shape in group: {e}")

    return elements
