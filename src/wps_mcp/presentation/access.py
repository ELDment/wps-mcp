"""Resolve presentation targets before navigation or native mutation."""

from wps_mcp.models import NativeObject
from wps_mcp.native.runtime import get_session
from wps_mcp.native.slide_order import slide_at
from wps_mcp.presentation.shapes.lookup import resolve_shape
from wps_mcp.presentation.shapes.models import ShapeInput


def get_slide(slide_index: int, document: str | None = None) -> NativeObject:
    """Resolve an in-range slide in the explicitly selected document."""
    presentation = get_session("wpp").get_document(document)
    return slide_at(presentation, slide_index, check_bounds=True)


def get_slide_and_shape(
    params: ShapeInput,
) -> tuple[NativeObject, NativeObject]:
    """Resolve the requested shape together with its containing slide."""
    slide = params.resolve_slide(
        get_session("wpp").get_document(params.document), check_bounds=True
    )
    return slide, resolve_shape(slide, params.shape_name_or_index)


def get_shape(params: ShapeInput) -> NativeObject:
    """Resolve an unambiguous shape in the selected document."""
    _, shape = get_slide_and_shape(params)
    return shape
