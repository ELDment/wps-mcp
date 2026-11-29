"""Navigate the requested editor window for explicit UI operations."""

from wps_mcp.errors import WpsError
from wps_mcp.models import NativeObject
from wps_mcp.native.objects import capabilities_for
from wps_mcp.native.slide_order import has_bound_slides


def goto_view_slide(
    view: NativeObject,
    slide: NativeObject,
    slide_id: int | None,
    *,
    skip_current: bool = False,
) -> None:
    """Navigate by position and confirm a bound slide's identity."""
    if slide_id is None and has_bound_slides():
        slide_id = slide.SlideID
    if skip_current:
        current = view.Slide
        if slide_id is not None:
            if current.SlideID == slide_id:
                return
        elif current.SlideIndex == slide.SlideIndex:
            return
    view.GotoSlide(slide.SlideIndex)
    if slide_id is not None and view.Slide.SlideID != slide_id:
        raise WpsError(
            "Slide order changed during navigation; inspect the view"
        )


def show_slide(
    window: NativeObject, slide: NativeObject, *, slide_id: int | None = None
) -> None:
    """Navigate once; WPP rejects a same-page jump in its thumbnail pane."""
    skip_views = capabilities_for(window).skip_current_slide_views
    goto_view_slide(
        window.View,
        slide,
        slide_id,
        skip_current=bool(skip_views) and window.ViewType in skip_views,
    )
