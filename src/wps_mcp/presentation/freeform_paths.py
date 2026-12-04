"""Read explicit DrawingML freeform paths in slide coordinates."""

from collections.abc import Callable
from dataclasses import dataclass
from math import cos, radians, sin
from xml.etree.ElementTree import Element

from wps_mcp.models import JsonObject

_Point = tuple[float, float]
_Transform = Callable[[_Point], _Point]
_POINT_COUNTS = {"moveTo": 1, "lnTo": 1, "quadBezTo": 2, "cubicBezTo": 3}
_EMU_PER_POINT = 12700


@dataclass(slots=True)
class _PathNode:
    """A path point and the segment leading to the next vertex."""

    point: _Point
    role: str
    segment_type: str = "inaccessible"


def _required_element(element: Element, path: str) -> Element:
    child = element.find(path)
    if child is None:
        raise ValueError(f"Freeform has no {path} in its presentation copy")
    return child


def _coordinates(element: Element, x_attr: str, y_attr: str) -> _Point:
    try:
        return int(element.attrib[x_attr]), int(element.attrib[y_attr])
    except (KeyError, ValueError) as error:
        raise ValueError(
            "Freeform path requires explicit numeric coordinates"
        ) from error


def _axis_scale(source_size: float, target_size: float) -> float:
    if source_size != 0:
        return target_size / source_size
    if target_size != 0:
        raise ValueError("Freeform coordinate space has zero extent")
    return 0.0


def _parent_transform(
    transform: Element, path: Element | None = None
) -> _Transform:
    """Map path units or group child coordinates into the parent space."""
    left, top = _coordinates(_required_element(transform, "{*}off"), "x", "y")
    width, height = _coordinates(
        _required_element(transform, "{*}ext"), "cx", "cy"
    )
    if path is None:
        origin_x, origin_y = _coordinates(
            _required_element(transform, "{*}chOff"), "x", "y"
        )
        source_width, source_height = _coordinates(
            _required_element(transform, "{*}chExt"), "cx", "cy"
        )
    else:
        origin_x, origin_y = 0.0, 0.0
        source_width = int(path.get("w", width))
        source_height = int(path.get("h", height))
    scale_x = _axis_scale(source_width, width)
    scale_y = _axis_scale(source_height, height)
    flip_x = transform.get("flipH") in ("true", "1")
    flip_y = transform.get("flipV") in ("true", "1")
    angle = radians(int(transform.get("rot", "0")) / 60000)
    cosine, sine = cos(angle), sin(angle)

    def to_parent(point: _Point) -> _Point:
        # DrawingML flips and rotates around the center of the target box.
        x = (point[0] - origin_x) * scale_x - width / 2
        y = (point[1] - origin_y) * scale_y - height / 2
        if flip_x:
            x = -x
        if flip_y:
            y = -y
        return (
            left + width / 2 + x * cosine - y * sine,
            top + height / 2 + x * sine + y * cosine,
        )

    return to_parent


def _path_nodes(path: Element) -> list[_PathNode]:
    """Associate segment types with their starting vertices."""
    nodes: list[_PathNode] = []
    start: _Point | None = None
    for command in path:
        kind = command.tag.rsplit("}", 1)[-1]
        if kind == "close" and start is not None:
            last = nodes[-1]
            if last.point != start:
                last.segment_type = "line"
                nodes.append(_PathNode(start, "closing"))
            else:
                last.role = "closing"
            continue
        if kind not in _POINT_COUNTS:
            raise ValueError(f"Unsupported freeform path command: {kind}")
        points = [
            _coordinates(point, "x", "y") for point in command.findall("{*}pt")
        ]
        if len(points) != _POINT_COUNTS[kind]:
            raise ValueError(f"Invalid number of points for {kind}")
        if kind == "moveTo":
            start = points[0]
            nodes.append(_PathNode(start, "start"))
            continue
        if start is None:
            raise ValueError("Freeform path must begin with moveTo")
        if kind == "lnTo":
            nodes[-1].segment_type = "line"
        else:
            nodes[-1].segment_type = "curve"
            nodes.extend(_PathNode(point, "control") for point in points[:-1])
        nodes.append(_PathNode(points[-1], "vertex"))
    return nodes


def freeform_nodes(
    shape: Element, groups: tuple[Element, ...]
) -> list[JsonObject]:
    """Flatten path points in drawing order, including curve controls."""
    properties = _required_element(shape, "{*}spPr")
    path_list = _required_element(properties, "{*}custGeom/{*}pathLst")
    shape_transform = _required_element(properties, "{*}xfrm")
    group_transforms = [
        _parent_transform(_required_element(group, "{*}grpSpPr/{*}xfrm"))
        for group in reversed(groups)
    ]
    result: list[JsonObject] = []
    for path_index, path in enumerate(path_list.findall("{*}path"), 1):
        to_parent = _parent_transform(shape_transform, path)
        for node in _path_nodes(path):
            point = to_parent(node.point)
            for transform in group_transforms:
                point = transform(point)
            result.append(
                {
                    "index": len(result) + 1,
                    "path_index": path_index,
                    "role": node.role,
                    "x": round(point[0] / _EMU_PER_POINT, 2),
                    "y": round(point[1] / _EMU_PER_POINT, 2),
                    "editing_type": "inaccessible",
                    "segment_type": node.segment_type,
                }
            )
    return result
