"""Check slide coordinates and node ordering in presentation snapshots."""

from xml.etree.ElementTree import Element, fromstring

import pytest

from wps_mcp.presentation.freeform_paths import freeform_nodes


def _shape_with_paths(paths: str, transform_attributes: str = "") -> Element:
    return fromstring(
        f"""
        <sp><spPr>
          <xfrm {transform_attributes}>
            <off x="12700" y="25400"/>
            <ext cx="127000" cy="254000"/>
          </xfrm>
          <custGeom><pathLst>{paths}</pathLst></custGeom>
        </spPr></sp>
        """
    )


def test_cubic_controls_and_explicit_closing_vertex() -> None:
    shape = _shape_with_paths(
        """
        <path w="10" h="10">
          <moveTo><pt x="0" y="0"/></moveTo>
          <cubicBezTo>
            <pt x="2" y="1"/>
            <pt x="8" y="2"/>
            <pt x="10" y="5"/>
          </cubicBezTo>
          <lnTo><pt x="0" y="0"/></lnTo>
          <close/>
        </path>
        <path><moveTo><pt x="12700" y="25400"/></moveTo></path>
        """
    )
    nodes = freeform_nodes(shape, ())
    assert [(node["x"], node["y"]) for node in nodes] == [
        (1, 2),
        (3, 4),
        (9, 6),
        (11, 12),
        (1, 2),
        (2, 4),
    ]
    assert [node["role"] for node in nodes] == [
        "start",
        "control",
        "control",
        "vertex",
        "closing",
        "start",
    ]
    assert [node["segment_type"] for node in nodes] == [
        "curve",
        "inaccessible",
        "inaccessible",
        "line",
        "inaccessible",
        "inaccessible",
    ]
    assert [node["path_index"] for node in nodes] == [1, 1, 1, 1, 1, 2]
    assert [node["index"] for node in nodes] == list(range(1, 7))
    assert all(node["editing_type"] == "inaccessible" for node in nodes)


def test_subpaths_with_group_scale_flip_and_shape_rotation() -> None:
    shape = _shape_with_paths(
        """
        <path w="10" h="20">
          <moveTo><pt x="0" y="0"/></moveTo>
          <lnTo><pt x="10" y="20"/></lnTo>
          <close/>
          <moveTo><pt x="5" y="10"/></moveTo>
          <quadBezTo><pt x="10" y="20"/><pt x="0" y="0"/></quadBezTo>
          <close/>
        </path>
        """,
        transform_attributes='rot="5400000"',
    )
    group = fromstring(
        """
        <grpSp><grpSpPr>
          <xfrm flipH="1">
            <off x="127000" y="254000"/>
            <ext cx="254000" cy="254000"/>
            <chOff x="12700" y="25400"/>
            <chExt cx="127000" cy="254000"/>
          </xfrm>
        </grpSpPr></grpSp>
        """
    )
    nodes = freeform_nodes(shape, (group,))
    assert [(node["x"], node["y"]) for node in nodes] == [
        (0, 25),
        (40, 35),
        (0, 25),
        (20, 30),
        (40, 35),
        (0, 25),
        (20, 30),
    ]


@pytest.mark.parametrize(
    ("command", "message"),
    [
        ("<arcTo/>", "arcTo"),
        ('<lnTo><pt x="adj" y="0"/></lnTo>', "numeric"),
        ('<cubicBezTo><pt x="0" y="0"/></cubicBezTo>', "number of points"),
    ],
)
def test_unrepresentable_paths_report_an_error(
    command: str, message: str
) -> None:
    path = f'<path><moveTo><pt x="0" y="0"/></moveTo>{command}</path>'
    with pytest.raises(ValueError, match=message):
        freeform_nodes(_shape_with_paths(path), ())
