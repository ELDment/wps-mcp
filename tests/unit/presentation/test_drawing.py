"""Behavior checks for drawing preflight and shared native style."""

from types import SimpleNamespace
from unittest.mock import Mock, PropertyMock

import pytest
from pydantic import ValidationError

from wps_mcp.errors import (
    NativeError,
    OperationTimeoutError,
    UnknownOutcomeError,
    WpsUnavailableError,
)
from wps_mcp.models import JsonObject
from wps_mcp.presentation import connectors, freeform
from wps_mcp.presentation import layouts as layout
from wps_mcp.presentation import styles as style
from wps_mcp.presentation.shapes import formatting as shape_formatting
from wps_mcp.presentation.shapes import inspection as shape_inspection


@pytest.fixture
def drawing_session(monkeypatch: pytest.MonkeyPatch) -> Mock:
    session = Mock()
    for module in (connectors, freeform, layout, style):
        monkeypatch.setattr(module, "get_session", Mock(return_value=session))
    return session


def test_batch_validates_all_parameters_before_resolving_targets(
    drawing_session: Mock,
) -> None:
    with pytest.raises(ValidationError, match="font_color"):
        style.ApplyStyleInput.model_validate(
            {
                "slide_index": 1,
                "shapes": ["first", "second"],
                "operations": [
                    {"kind": "fill", "options": {"fill_type": "solid"}},
                    {"kind": "line", "options": {"font_color": "#fff"}},
                ],
            }
        )
    drawing_session.get_document.assert_not_called()


@pytest.mark.parametrize(
    "key", ["document", "slide_index", "shape_name_or_index"]
)
def test_batch_rejects_embedded_selectors(
    drawing_session: Mock, key: str
) -> None:
    with pytest.raises(ValidationError, match=key):
        style.ApplyStyleInput.model_validate(
            {
                "slide_index": 1,
                "shapes": ["first"],
                "operations": [{"kind": "line", "options": {key: 1}}],
            }
        )
    drawing_session.get_document.assert_not_called()


def test_batch_resolves_all_shapes_before_first_write(
    drawing_session: Mock,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    resolver = Mock(side_effect=[Mock(), ValueError("Missing second shape")])
    apply = Mock()
    monkeypatch.setattr(style, "resolve_shape", resolver)
    monkeypatch.setattr(style, "apply_formatting", apply)
    params = style.ApplyStyleInput.model_validate(
        {
            "slide_index": 1,
            "shapes": ["first", "missing"],
            "operations": [{"kind": "line", "options": {"weight": 2.0}}],
        }
    )
    with pytest.raises(ValueError, match="Missing second"):
        style.apply_style(params)
    apply.assert_not_called()
    assert resolver.call_count == 2


def test_batch_checks_text_effect_targets_before_writing(
    drawing_session: Mock,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    first = Mock(Name="first", HasTextFrame=True)
    second = Mock(Name="second", HasTextFrame=False)
    monkeypatch.setattr(
        style, "resolve_shape", Mock(side_effect=[first, second])
    )
    apply = Mock()
    monkeypatch.setattr(style, "apply_effect", apply)
    params = style.ApplyStyleInput.model_validate(
        {
            "slide_index": 1,
            "shapes": ["first", "second"],
            "operations": [
                {"kind": "glow", "options": {"target": "text", "radius": 3.0}}
            ],
        }
    )
    with pytest.raises(ValueError, match="second.*text frame"):
        style.apply_style(params)
    apply.assert_not_called()


def test_batch_validates_each_operation_once_and_keeps_warnings(
    drawing_session: Mock,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    shapes = [Mock(Name="first"), Mock(Name="second")]
    monkeypatch.setattr(style, "resolve_shape", Mock(side_effect=shapes))
    apply = Mock(
        return_value={"success": True, "warnings": ["Visible caution"]}
    )
    monkeypatch.setattr(style, "apply_formatting", apply)
    params = style.ApplyStyleInput.model_validate(
        {
            "slide_index": 1,
            "shapes": ["first", "second"],
            "operations": [{"kind": "fill", "options": {"fill_type": "none"}}],
        }
    )
    result = style.apply_style(params)
    assert result["status"] == "success"
    assert result["completed_operations"] == 2
    assert apply.call_args_list[0].args[1] is apply.call_args_list[1].args[1]
    assert apply.call_count == 2
    assert result["results"][1]["operations"][0]["warnings"] == [
        "Visible caution"
    ]


def test_batch_reports_runtime_partial_changes_and_continues(
    drawing_session: Mock,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(style, "resolve_shape", Mock(return_value=Mock()))
    apply = Mock(
        side_effect=[
            RuntimeError("Native write failed"),
            {"success": True},
        ]
    )
    monkeypatch.setattr(style, "apply_formatting", apply)
    params = style.ApplyStyleInput.model_validate(
        {
            "slide_index": 1,
            "shapes": ["first"],
            "operations": [
                {"kind": "line", "options": {"weight": 2.0}},
                {"kind": "fill", "options": {"fill_type": "none"}},
            ],
        }
    )
    result = style.apply_style(params)
    assert result["status"] == "partial_success"
    assert result["completed_operations"] == result["failed_operations"] == 1
    assert result["results"][0]["operations"][0]["may_have_changes"] is True
    assert result["results"][0]["operations"][1]["success"] is True


def test_glow_preserves_warning_for_invisible_shape_outline() -> None:
    shape = SimpleNamespace(
        Name="caption",
        HasTextFrame=True,
        Fill=SimpleNamespace(Visible=0),
        Line=SimpleNamespace(Visible=0),
        Glow=SimpleNamespace(Radius=0, Color=SimpleNamespace(RGB=0)),
    )
    params = shape_formatting.GlowOptions(radius=5.0, color="#123456")
    result = shape_formatting.apply_effect(shape, params)
    assert shape.Glow.Radius == 5.0
    assert shape.Glow.Color.RGB == 0x563412
    assert "target='text'" in result["warnings"][0]


def test_solid_fill_restores_visibility_after_no_fill() -> None:
    fill = SimpleNamespace(
        Visible=0, Solid=Mock(), ForeColor=SimpleNamespace(RGB=0)
    )
    shape = SimpleNamespace(Name="box", Fill=fill)
    shape_formatting.apply_formatting(
        shape,
        shape_formatting.FillOptions(fill_type="solid", color="#f00"),
    )
    assert fill.Visible == -1
    assert fill.ForeColor.RGB == 255
    fill.Solid.assert_called_once_with()


@pytest.mark.parametrize(
    "values",
    [
        {"fill_type": "gradient", "gradient_style": "unknown"},
        {"fill_type": "solid", "color": "not-a-color"},
        {"fill_type": "none", "transparency": 1.5},
    ],
)
def test_fill_rejects_invalid_parameters(values: JsonObject) -> None:
    with pytest.raises(ValidationError):
        shape_formatting.FillOptions(**values)


def test_connector_resolves_both_endpoints_before_creating(
    drawing_session: Mock,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(
        connectors,
        "resolve_shape",
        Mock(side_effect=[Mock(), ValueError("Missing target")]),
    )
    with pytest.raises(ValueError, match="Missing target"):
        connectors.add_connector(
            connectors.AddConnectorInput(
                slide_index=1, begin_shape="first", end_shape="missing"
            )
        )
    shapes = drawing_session.get_document().Slides().Shapes
    shapes.AddConnector.assert_not_called()


def test_connector_reconnect_failure_precedes_line_edits(
    drawing_session: Mock,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(
        connectors,
        "resolve_shape",
        Mock(
            side_effect=[Mock(Connector=True), ValueError("Missing endpoint")]
        ),
    )
    apply = Mock()
    monkeypatch.setattr(connectors, "apply_formatting", apply)
    with pytest.raises(ValueError, match="Missing endpoint"):
        connectors.format_connector(
            connectors.FormatConnectorInput(
                slide_index=1,
                shape_name_or_index="line",
                weight=2.0,
                end_shape="missing",
            )
        )
    apply.assert_not_called()


def test_connector_resolves_direction_without_distance_bias() -> None:
    sites = Mock(
        Count=3, side_effect=[(100.0, 50.0), (50.0, 150.0), (0.0, 50.0)]
    )
    shape = SimpleNamespace(
        Name="box", Left=0, Top=0, Width=100, Height=100, ConnectionSites=sites
    )
    assert connectors.resolve_site(shape, "right") == 1


def test_connector_rejects_out_of_range_numeric_site() -> None:
    shape = SimpleNamespace(Name="box", ConnectionSiteCount=4)
    with pytest.raises(ValueError, match="4 connection sites"):
        connectors.resolve_site(shape, 5)


def test_freeform_line_forces_auto_and_corner_requires_controls() -> None:
    line = freeform.NodeSpec(
        segment_type="line", editing_type="corner", x1=1, y1=2
    )
    assert line.editing_type == "auto"
    assert line.native_arguments() == (0, 0, 1.0, 2.0)
    with pytest.raises(ValidationError, match="require x2"):
        freeform.NodeSpec(
            segment_type="curve", editing_type="corner", x1=1, y1=2
        )


def test_freeform_insert_reuses_corner_curve_arguments() -> None:
    params = freeform.InsertNodeInput(
        slide_index=1,
        shape_name="path",
        after_index=1,
        segment_type="curve",
        editing_type="corner",
        x1=1,
        y1=2,
        x2=3,
        y2=4,
        x3=5,
        y3=6,
    )
    assert params.native_arguments() == (1, 1, 1.0, 2.0, 3.0, 4.0, 5.0, 6.0)


def test_background_resolves_every_slide_before_changing_first(
    drawing_session: Mock,
) -> None:
    first = Mock()
    drawing_session.get_document().Slides.side_effect = [
        first,
        ValueError("Slide missing"),
    ]
    with pytest.raises(ValueError, match="Slide missing"):
        layout.set_slide_background(
            layout.SetSlideBackgroundInput(
                slide_indices=[1, 99], fill_type="solid", color="#fff"
            )
        )
    first.Background.Fill.Solid.assert_not_called()


def test_four_three_size_matches_creation_preset(
    drawing_session: Mock,
) -> None:
    result = layout.set_slide_size(layout.SetSlideSizeInput(preset="4:3"))
    assert result["width_points"] == 720
    assert result["height_points"] == 540


@pytest.mark.parametrize("fails", [False, True])
def test_background_reports_bound_slide_after_an_insert(
    drawing_session: Mock, fails: bool
) -> None:
    slide = Mock(SlideIndex=2, SlideID=102)
    drawing_session.get_document().Slides.return_value = slide

    def insert_before_background() -> None:
        slide.SlideIndex = 3
        if fails:
            raise ValueError("native fill rejected")

    slide.Background.Fill.Solid.side_effect = insert_before_background
    result = layout.set_slide_background(
        layout.SetSlideBackgroundInput(
            slide_index=2, fill_type="solid", color="#fff"
        )
    )
    assert (result["slide_index"], result["slide_id"]) == (3, 102)
    outcome = result["results"][0]
    assert (outcome["slide_index"], outcome["slide_id"]) == (3, 102)
    assert outcome["status"] == ("failed" if fails else "success")
    assert result["slide_indices"] == ([] if fails else [3])
    assert result["slide_ids"] == ([] if fails else [102])


def test_background_rejects_ambiguous_slide_selection(
    drawing_session: Mock,
) -> None:
    with pytest.raises(ValidationError, match="exactly one"):
        layout.SetSlideBackgroundInput(
            slide_index=1, slide_indices=[2], fill_type="master"
        )
    drawing_session.get_document.assert_not_called()


def test_background_keeps_receipt_if_page_disappears(
    drawing_session: Mock,
) -> None:
    slide = Mock(SlideID=102)
    type(slide).SlideIndex = PropertyMock(side_effect=NativeError("page gone"))
    drawing_session.get_document().Slides.return_value = slide
    result = layout.set_slide_background(
        layout.SetSlideBackgroundInput(slide_index=2, fill_type="master")
    )
    assert result["status"] == "success"
    assert result["slide_id"] == 102
    assert result["slide_index"] is None
    assert result["results"][0]["position_warning"] == "page gone"


def test_regular_shape_inspection_never_queries_connector_format(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    shape = Mock(
        Name="Rectangle",
        Id=1,
        Type=1,
        Left=0,
        Top=0,
        Width=100,
        Height=50,
        Rotation=0,
        ZOrderPosition=1,
        Connector=False,
        HasTextFrame=False,
        LockAspectRatio=0,
    )
    for member in ("Glow", "Fill", "Line"):
        setattr(
            type(shape),
            member,
            PropertyMock(side_effect=NativeError(member, -2147352573)),
        )
    forbidden = PropertyMock(side_effect=AssertionError("unsafe getter"))
    type(shape).ConnectorFormat = forbidden
    session = Mock()
    slide = session.get_document.return_value.Slides.return_value
    slide.TimeLine.MainSequence.Count = 0
    shape.Adjustments.Count = 0
    monkeypatch.setattr(
        shape_inspection, "get_session", Mock(return_value=session)
    )
    monkeypatch.setattr(
        shape_inspection, "resolve_shape", Mock(return_value=shape)
    )
    result = shape_inspection.get_shape_info(
        shape_inspection.ShapeIdentifierInput(
            slide_index=1, shape_name="Rectangle"
        )
    )
    assert result["name"] == "Rectangle"
    forbidden.assert_not_called()


@pytest.mark.parametrize(
    "error_type",
    [UnknownOutcomeError, OperationTimeoutError, WpsUnavailableError],
)
def test_batch_stops_when_native_execution_state_is_unresolved(
    drawing_session: Mock,
    monkeypatch: pytest.MonkeyPatch,
    error_type: type[Exception],
) -> None:
    monkeypatch.setattr(style, "resolve_shape", Mock(return_value=Mock()))
    failure = error_type("native outcome unavailable")
    apply = Mock(side_effect=[failure, {"success": True}])
    monkeypatch.setattr(style, "apply_formatting", apply)
    params = style.ApplyStyleInput.model_validate(
        {
            "slide_index": 1,
            "shapes": ["first", "second"],
            "operations": [{"kind": "fill", "options": {"fill_type": "none"}}],
        }
    )
    with pytest.raises(error_type) as caught:
        style.apply_style(params)
    assert caught.value is failure
    assert apply.call_count == 1


def test_temporary_style_shape_is_retained_for_unknown_outcome() -> None:
    scratch = SimpleNamespace(Delete=Mock())
    slide = SimpleNamespace(
        Shapes=SimpleNamespace(AddShape=Mock(return_value=scratch))
    )
    with pytest.raises(UnknownOutcomeError):
        with style._temporary_shape(slide):
            raise UnknownOutcomeError("native call may still use shape")
    scratch.Delete.assert_not_called()


def test_shape_inspection_retains_readable_metadata_after_missing_fields() -> (
    None
):
    shape = SimpleNamespace(
        Fill=SimpleNamespace(Type=1, Visible=True, Transparency=0.25),
        Line=SimpleNamespace(
            Visible=True,
            ForeColor=SimpleNamespace(RGB=0x332211),
            DashStyle=1,
            Transparency=0.5,
        ),
        Connector=True,
        ConnectorFormat=SimpleNamespace(
            BeginConnected=True,
            BeginConnectedShape=SimpleNamespace(Name="begin"),
            EndConnected=True,
            EndConnectedShape=SimpleNamespace(Name="end"),
            EndConnectionSite=3,
        ),
    )
    assert shape_inspection._fill_info(shape) == {
        "type": 1,
        "visible": True,
        "transparency": 0.25,
    }
    assert shape_inspection._line_info(shape) == {
        "visible": True,
        "color_hex": "#112233",
        "dash_style": "solid",
        "transparency": 0.5,
    }
    assert shape_inspection._connector_info(shape) == {
        "begin_connected_shape": "begin",
        "end_connected_shape": "end",
        "end_connection_site": 3,
    }
    assert shape_inspection._adjustment_info(shape) == {}


def test_shape_inspection_retains_other_adjustments_when_one_is_missing() -> (
    None
):
    class Adjustments:
        Count = 3

        def __getitem__(self, index: int) -> float:
            if index == 2:
                raise NativeError("unavailable adjustment", -2147352573)
            return index / 10

    shape = SimpleNamespace(Adjustments=Adjustments())
    assert shape_inspection._adjustment_info(shape) == {
        "adjustments": {"1": 0.1, "3": 0.3},
        "adjustments_count": 2,
    }
