"""Data safety and resource ownership tests for presentation tables/charts."""

from contextlib import nullcontext
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import Mock, PropertyMock
from xml.etree.ElementTree import fromstring
from zipfile import ZipFile

import pytest
from pydantic import ValidationError

from wps_mcp.errors import NativeError, UnknownOutcomeError
from wps_mcp.models import JsonObject
from wps_mcp.native.javascript import JsObject
from wps_mcp.native.rpc import RpcObject
from wps_mcp.presentation import access, charts, tables
from wps_mcp.presentation.snapshot import NAMESPACES, ShapeSnapshot


@pytest.fixture
def chart_environment(
    monkeypatch: pytest.MonkeyPatch,
) -> tuple[Mock, Mock, Mock]:
    chart = Mock()
    workbook = chart.ChartData.Workbook
    worksheet = workbook.Worksheets.return_value
    worksheet.Name = "Sheet1"
    series = Mock(Name="Revenue", XValues=["A", "B"], Values=[10.0, 20.0])
    series.Formula = "=SERIES(Sheet1!$B$1,Sheet1!$A$2:$A$3,Sheet1!$B$2:$B$3,1)"
    collection = Mock(Count=1)
    chart.SeriesCollection.side_effect = lambda index=None: (
        collection if index is None else series
    )
    shape = Mock(Name="Chart 1", HasChart=True, Chart=chart)
    session = Mock()
    monkeypatch.setattr(charts, "get_session", lambda component: session)
    session.get_document.return_value.Slides.Count = 1
    monkeypatch.setattr(
        charts, "resolve_shape", lambda slide, identifier: shape
    )
    return chart, workbook, worksheet


@pytest.fixture
def table_environment(monkeypatch: pytest.MonkeyPatch) -> tuple[Mock, Mock]:
    table = Mock()
    table.Rows.Count = 2
    table.Columns.Count = 2
    shape = Mock(Name="Table 1", HasTable=True, Table=table)
    session = Mock()
    monkeypatch.setattr(tables, "get_session", lambda component: session)
    session.get_document.return_value.Slides.Count = 1
    monkeypatch.setattr(access, "get_session", lambda component: session)
    monkeypatch.setattr(
        access, "resolve_shape", lambda slide, identifier: shape
    )
    return table, session


@pytest.mark.parametrize(
    "value", [True, "12", None, float("nan"), float("inf")]
)
def test_chart_values_must_be_finite_numbers(value: object) -> None:
    with pytest.raises(ValidationError):
        charts.ChartSeriesInput.model_validate(
            {"name": "Sales", "values": [value]}
        )


def test_chart_series_dimensions_are_validated_before_execution() -> None:
    with pytest.raises(ValidationError, match="one value per category"):
        charts.SetChartDataInput.model_validate(
            {
                "slide_index": 1,
                "shape_name_or_index": 1,
                "categories": ["A", "B"],
                "series": [{"name": "Sales", "values": [1]}],
            }
        )


def test_chart_workbook_borrowed_is_never_closed() -> None:
    chart = Mock()
    with charts.chart_workbook(chart) as workbook:
        assert workbook is chart.ChartData.Workbook
    chart.ChartData.Activate.assert_not_called()
    workbook.Close.assert_not_called()


def test_chart_workbook_owned_closes_on_error() -> None:
    data, workbook = Mock(), Mock()
    type(data).Workbook = PropertyMock(
        side_effect=[NativeError("inactive", -1), workbook]
    )
    chart = SimpleNamespace(ChartData=data)
    with pytest.raises(ValueError, match="operation"):
        with charts.chart_workbook(chart):
            raise ValueError("operation")
    data.Activate.assert_called_once_with()
    workbook.Close.assert_called_once_with(False)


def test_chart_workbook_cleanup_failure_is_reported() -> None:
    data, workbook = Mock(), Mock()
    type(data).Workbook = PropertyMock(
        side_effect=[NativeError("inactive", -1), workbook]
    )
    workbook.Close.side_effect = RuntimeError("cleanup")
    with pytest.raises(RuntimeError, match="cleanup"):
        with charts.chart_workbook(SimpleNamespace(ChartData=data)):
            pass


def test_chart_workbook_cleanup_preserves_original_error(
    caplog: pytest.LogCaptureFixture,
) -> None:
    data, workbook = Mock(), Mock()
    type(data).Workbook = PropertyMock(
        side_effect=[NativeError("inactive", -1), workbook]
    )
    workbook.Close.side_effect = RuntimeError("cleanup")
    with pytest.raises(ValueError, match="operation"):
        with charts.chart_workbook(SimpleNamespace(ChartData=data)):
            raise ValueError("operation")
    assert "Cannot close the chart workbook" in caplog.text


@pytest.mark.parametrize(
    "formula",
    [
        "=SERIES(Sheet2!$B$1,Sheet2!$A$2:$A$3,Sheet2!$B$2:$B$3,1)",
        "=SERIES(Sheet1!$B$1,Sheet1!$A$2:$A$3,Sheet1!$C$2:$C$3,1)",
        '=SERIES("Revenue",{1,2},{10,20},1)',
    ],
)
def test_chart_unsupported_sources_are_rejected_before_writing(
    chart_environment: tuple[Mock, Mock, Mock],
    formula: str,
) -> None:
    chart, workbook, worksheet = chart_environment
    chart.SeriesCollection(1).Formula = formula
    params = charts.SetChartDataInput.model_validate(
        {
            "slide_index": 1,
            "shape_name_or_index": "Chart 1",
            "categories": ["A", "B"],
            "series": [{"name": "Revenue", "values": [10, 20]}],
        }
    )
    with pytest.raises(NotImplementedError, match="Unsupported chart source"):
        charts.set_chart_data(params)
    worksheet.Cells.assert_not_called()
    workbook.Close.assert_not_called()


def test_chart_resize_is_rejected_before_writing(
    chart_environment: tuple[Mock, Mock, Mock],
) -> None:
    _, _, worksheet = chart_environment
    params = charts.SetChartDataInput.model_validate(
        {
            "slide_index": 1,
            "shape_name_or_index": 1,
            "categories": ["A"],
            "series": [{"name": "Revenue", "values": [10]}],
        }
    )
    with pytest.raises(NotImplementedError, match="resize chart categories"):
        charts.set_chart_data(params)
    worksheet.Cells.assert_not_called()


def test_chart_write_escapes_labels_and_verifies_plotted_values(
    chart_environment: tuple[Mock, Mock, Mock],
) -> None:
    chart, workbook, worksheet = chart_environment
    cells: dict[tuple[int, int], Mock] = {}

    def get_cell(row: int, column: int) -> Mock:
        return cells.setdefault((row, column), Mock())

    worksheet.Cells.side_effect = get_cell
    chart.SeriesCollection(1).XValues = ["=1+1", " B "]
    chart.SeriesCollection(1).Name = "=SUM(A1:A2)"
    params = charts.SetChartDataInput.model_validate(
        {
            "slide_index": 1,
            "shape_name_or_index": 1,
            "categories": ["=1+1", " B "],
            "series": [{"name": "=SUM(A1:A2)", "values": [10, 20]}],
        }
    )
    assert charts.set_chart_data(params)["verified"] is True
    assert cells[(2, 1)].Value2 == "'=1+1"
    assert cells[(3, 1)].Value2 == "' B "
    assert cells[(1, 2)].Value2 == "'=SUM(A1:A2)"
    assert cells[(2, 2)].Value2 == 10
    workbook.Close.assert_not_called()


def test_chart_stale_plotted_data_does_not_report_success(
    chart_environment: tuple[Mock, Mock, Mock],
) -> None:
    params = charts.SetChartDataInput.model_validate(
        {
            "slide_index": 1,
            "shape_name_or_index": 1,
            "categories": ["A", "B"],
            "series": [{"name": "Revenue", "values": [99, 20]}],
        }
    )
    with pytest.raises(RuntimeError, match="plotted data differs"):
        charts.set_chart_data(params)


def test_rpc_chart_write_is_rejected_before_activation(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    native = SimpleNamespace(ChartData=Mock())
    chart = RpcObject(native, SimpleNamespace())
    resolve = Mock(return_value=SimpleNamespace(Chart=chart))
    monkeypatch.setattr(charts, "_get_chart_shape", resolve)
    params = charts.SetChartDataInput(
        slide_index=1,
        shape_name_or_index="Chart 1",
        categories=["A"],
        series=[charts.ChartSeriesInput(name="Revenue", values=[1.0])],
    )
    with pytest.raises(NotImplementedError, match="data was not changed"):
        charts.set_chart_data(params)
    resolve.assert_called_once_with(params)
    native.ChartData.Activate.assert_not_called()


def test_rpc_chart_activation_is_not_repeated_while_series_initialize(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    chart = Mock(spec=RpcObject)
    chart.ChartData = Mock()
    expected = (["A"], [{"name": "Revenue", "values": [10.0]}])
    reader = Mock(
        side_effect=[NativeError("series not ready", -2147483639), expected]
    )
    monkeypatch.setattr(charts, "_read_chart_series", reader)
    monkeypatch.setattr(charts.time, "sleep", Mock())
    assert charts._read_external_chart(chart) == expected
    chart.ChartData.Activate.assert_called_once_with()
    assert reader.call_count == 2


def test_rpc_chart_other_errors_are_not_retried(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    chart = Mock(spec=RpcObject)
    chart.ChartData = Mock()
    reader = Mock(side_effect=NativeError("disconnected", -2147483640))
    monkeypatch.setattr(charts, "_read_chart_series", reader)
    with pytest.raises(NativeError, match="disconnected"):
        charts._read_external_chart(chart)
    reader.assert_called_once_with(chart)


def test_rpc_chart_read_does_not_request_an_unavailable_workbook(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    chart = Mock(spec=RpcObject)
    shape = SimpleNamespace(Name="Chart 1", Chart=chart)
    monkeypatch.setattr(
        charts, "_resolve_chart", Mock(return_value=(Mock(), Mock(), shape))
    )
    reader = Mock(return_value=(["A"], [{"name": "Sales", "values": [7.0]}]))
    workbook = Mock(side_effect=AssertionError("Workbook must not be queried"))
    monkeypatch.setattr(charts, "_read_external_chart", reader)
    monkeypatch.setattr(charts, "chart_workbook", workbook)
    result = charts.get_chart_data(
        charts.GetChartDataInput(slide_index=1, shape_name_or_index="Chart 1")
    )
    assert result["categories"] == ["A"]
    assert result["series"] == [{"name": "Sales", "values": [7.0]}]
    workbook.assert_not_called()


@pytest.mark.parametrize(
    ("bar_order", "expected_names"),
    [(0, [" Cached ", "Literal", None]), (1, [])],
)
def test_chart_snapshot_names_follow_plot_order_and_missing_cache(
    monkeypatch: pytest.MonkeyPatch,
    bar_order: int,
    expected_names: list[str | None],
) -> None:
    shape_element = fromstring(
        f"""<frame xmlns:a="{NAMESPACES["a"]}" xmlns:c="{NAMESPACES["c"]}"
                   xmlns:r="{NAMESPACES["r"]}">
            <a:graphic><a:graphicData>
                <c:chart r:id="rId9"/>
            </a:graphicData></a:graphic>
        </frame>"""
    )
    with ZipFile(BytesIO(), mode="w") as package:
        package.writestr(
            "ppt/slides/_rels/slide2.xml.rels",
            f"""<Relationships xmlns="{NAMESPACES["pr"]}">
                <Relationship Id="rId9" Target="../charts/chart7.xml"/>
            </Relationships>""",
        )
        package.writestr(
            "ppt/charts/chart7.xml",
            f"""<chartSpace xmlns="{NAMESPACES["c"]}"><chart><plotArea>
                <lineChart>
                    <ser><order val="1"/><tx><v>Literal</v></tx></ser>
                </lineChart>
                <barChart>
                    <ser>
                        <order val="{bar_order}"/>
                        <tx><strRef><strCache>
                            <pt idx="0"><v> Cached </v></pt>
                        </strCache></strRef></tx>
                    </ser>
                    <ser>
                        <order val="2"/>
                        <tx><strRef><f>Sheet1!D1</f></strRef></tx>
                    </ser>
                </barChart>
            </plotArea></chart></chartSpace>""",
        )
        snapshot = ShapeSnapshot(
            package, "ppt/slides/slide2.xml", shape_element, ()
        )
        monkeypatch.setattr(
            charts, "shape_snapshot", Mock(return_value=nullcontext(snapshot))
        )
        names = charts._read_series_names(Mock(), Mock(), Mock())
        assert names == expected_names


def test_chart_snapshot_refusal_preserves_values_but_lost_reply_propagates(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    chart = Mock(spec=JsObject)
    shape = Mock(Chart=chart, Name="Chart 1")
    monkeypatch.setattr(
        charts, "_resolve_chart", Mock(return_value=(Mock(), Mock(), shape))
    )
    series = [{"name": None, "values": [1.0]}]
    monkeypatch.setattr(
        charts, "_read_chart_series", Mock(return_value=(["A"], series))
    )
    monkeypatch.setattr(
        charts,
        "shape_snapshot",
        Mock(
            side_effect=[
                NativeError("copy refused"),
                UnknownOutcomeError("lost reply"),
            ]
        ),
    )
    params = charts.GetChartDataInput(slide_index=1, shape_name_or_index=1)
    data = charts.get_chart_data(params)
    assert data["series"] == series and data["categories"] == ["A"]
    assert "copy refused" in data["warnings"][0]
    with pytest.raises(UnknownOutcomeError, match="lost reply"):
        charts.get_chart_data(params)


def test_rpc_chart_add_verifies_series_without_owning_the_data_editor(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    chart = Mock(spec=RpcObject)
    session = Mock()
    shape = SimpleNamespace(Name="Chart 1", ZOrderPosition=2, Chart=chart)
    shapes = session.get_document.return_value.Slides.return_value.Shapes
    shapes.AddChart2.return_value = shape
    reader = Mock(return_value=(["A"], [{"name": "Sales", "values": [7.0]}]))
    workbook = Mock(side_effect=AssertionError("Workbook must not be queried"))
    monkeypatch.setattr(charts, "get_session", lambda component: session)
    monkeypatch.setattr(charts, "_read_external_chart", reader)
    monkeypatch.setattr(charts, "chart_workbook", workbook)
    result = charts.add_chart(charts.AddChartInput(slide_index=1))
    assert result["success"] and result["shape_name"] == "Chart 1"
    reader.assert_called_once_with(chart)
    workbook.assert_not_called()


def test_chart_layout_accepts_quoted_sheet_names(
    chart_environment: tuple[Mock, Mock, Mock],
) -> None:
    chart, _, worksheet = chart_environment
    worksheet.Name = "Q1's sales"
    sheet = "'Q1''s sales'"
    chart.SeriesCollection(
        1
    ).Formula = f"=SERIES({sheet}!$B$1,{sheet}!$A$2:$A$3,{sheet}!$B$2:$B$3,1)"
    charts._validate_chart_layout(chart, worksheet, 2, 1)


@pytest.mark.parametrize(
    "properties",
    [
        {"axis": "category", "min_scale": 1},
        {"axis": "value", "tick_label_spacing": 2},
        {"axis": "value", "log_base": 10},
        {"axis": "value", "log_scale": True, "min_scale": 0},
        {"axis": "value", "min_scale": 10, "max_scale": 1},
    ],
)
def test_invalid_chart_axis_combinations(properties: JsonObject) -> None:
    with pytest.raises(ValidationError):
        charts.FormatChartAxisInput.model_validate(
            {
                "slide_index": 1,
                "shape_name_or_index": 1,
                **properties,
            }
        )


@pytest.mark.parametrize("data", [[], [[]], [["A"], []], [["A"], ["B", "C"]]])
def test_table_batch_requires_rectangular_nonempty_data(
    data: list[list[str]],
) -> None:
    with pytest.raises(ValidationError):
        tables.SetTableDataInput(
            slide_index=1, shape_name_or_index=1, data=data
        )


@pytest.mark.parametrize("start_row,start_col", [(2, 1), (1, 2), (3, 3)])
def test_table_batch_overflow_performs_no_writes(
    table_environment: tuple[Mock, Mock],
    start_row: int,
    start_col: int,
) -> None:
    table, _ = table_environment
    params = tables.SetTableDataInput(
        slide_index=1,
        shape_name_or_index=1,
        start_row=start_row,
        start_col=start_col,
        data=[["A", "B"], ["C", "D"]],
    )
    with pytest.raises(ValueError, match="exceeds table bounds"):
        tables.set_table_data(params)
    table.Cell.assert_not_called()


def test_table_batch_preserves_whitespace_and_normalizes_newlines(
    table_environment: tuple[Mock, Mock],
) -> None:
    table, session = table_environment
    cells = {(row, column): Mock() for row in (1, 2) for column in (1, 2)}
    table.Cell.side_effect = lambda row, column: cells[(row, column)]
    params = tables.SetTableDataInput(
        document="selected.pptx",
        slide_index=1,
        shape_name_or_index=1,
        data=[[" A ", "B\r\nC"], ["D", "E\nF"]],
        bold_first_row=True,
    )
    result = tables.set_table_data(params)
    assert result["cells_set"] == 4
    assert cells[(1, 1)].Shape.TextFrame.TextRange.Text == " A "
    assert cells[(1, 2)].Shape.TextFrame.TextRange.Text == "B\rC"
    assert cells[(2, 2)].Shape.TextFrame.TextRange.Text == "E\rF"
    assert cells[(1, 1)].Shape.TextFrame.TextRange.Font.Bold == -1
    session.get_document.assert_called_once_with("selected.pptx")


def test_table_layout_checks_both_dimensions_before_editing(
    table_environment: tuple[Mock, Mock],
) -> None:
    table, _ = table_environment
    params = tables.SetTableLayoutInput(
        slide_index=1,
        shape_name_or_index=1,
        row_heights=[40],
        col_widths=[10, 20, 30],
    )
    with pytest.raises(ValueError, match="col_widths exceeds"):
        tables.set_table_layout(params)
    table.Rows.assert_not_called()
    table.Columns.assert_not_called()


def test_table_creation_rejects_invalid_dimensions() -> None:
    with pytest.raises(ValidationError):
        tables.AddTableInput(
            slide_index=1, rows=2, cols=2, row_heights=[10, -1]
        )
    with pytest.raises(ValidationError, match="row_heights exceeds"):
        tables.AddTableInput(
            slide_index=1, rows=2, cols=2, row_heights=[10, 20, 30]
        )


def test_table_diagonal_visibility_limit_is_reported(
    table_environment: tuple[Mock, Mock],
) -> None:
    table, _ = table_environment
    border = SimpleNamespace(Visible=0)
    table.Cell.return_value.Borders.Item.return_value = border
    result = tables.set_table_borders(
        tables.SetTableBordersInput(
            slide_index=1,
            shape_name_or_index=1,
            sides=["diagonal_down"],
            visible=True,
        )
    )
    assert border.Visible == 0
    assert result["cells_updated"] == 4
    assert result["warnings"]


def test_new_chart_owns_automatically_opened_workbook() -> None:
    chart = Mock()
    with charts.chart_workbook(chart, own_existing=True) as workbook:
        assert workbook is chart.ChartData.Workbook
    chart.ChartData.Activate.assert_not_called()
    workbook.Close.assert_called_once_with(False)


def test_chart_title_auto_layout_preserves_font(
    chart_environment: tuple[Mock, Mock, Mock],
) -> None:
    chart, _, _ = chart_environment
    chart.HasTitle = True
    chart.HasLegend = True
    title = chart.ChartTitle
    title.Text = "Quarterly sales"
    title.Font = SimpleNamespace(
        Name="Arial", Size=24, Bold=-1, Color=SimpleNamespace(RGB=255)
    )
    result = charts.format_chart(
        charts.FormatChartInput(
            slide_index=1, shape_name_or_index=1, title_position="top"
        )
    )
    assert result["has_title"] is True
    assert title.Text == "Quarterly sales"
    assert title.Font.Name == "Arial"
    assert title.Font.Size == 24
    assert title.Font.Color.RGB == 255


def test_chart_legend_validation_precedes_title_mutation(
    chart_environment: tuple[Mock, Mock, Mock],
) -> None:
    chart, _, _ = chart_environment
    chart.HasLegend = False
    chart.ChartTitle.Text = "Old title"
    with pytest.raises(ValueError, match="has_legend=true"):
        charts.format_chart(
            charts.FormatChartInput(
                slide_index=1,
                shape_name_or_index=1,
                title="New title",
                legend_position="bottom",
            )
        )
    assert chart.ChartTitle.Text == "Old title"
