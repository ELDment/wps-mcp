"""Read a selected shape from a temporary copy of the live presentation."""

import posixpath
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote, urlsplit
from xml.etree.ElementTree import Element, parse
from zipfile import ZipFile

from wps_mcp.models import NativeObject
from wps_mcp.native.components import SPECS
from wps_mcp.native.files import temporary_directory

NAMESPACES = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}
RELATIONSHIP_ID = f"{{{NAMESPACES['r']}}}id"


@dataclass(frozen=True, slots=True)
class ShapeSnapshot:
    """Locate a shape and its enclosing groups in an open slide part."""

    package: ZipFile
    slide_part: str
    element: Element
    groups: tuple[Element, ...]


def read_xml(package: ZipFile, part_name: str) -> Element:
    """Parse one XML part in the snapshot."""
    with package.open(part_name) as source:
        return parse(source).getroot()


def resolve_related_part(
    package: ZipFile, part_name: str, relationship_id: str
) -> str:
    """Resolve a relationship to another member of this package."""
    directory, filename = posixpath.split(part_name)
    rels_part = posixpath.join(directory, "_rels", filename + ".rels")
    relationships = read_xml(package, rels_part)
    for relationship in relationships.findall("pr:Relationship", NAMESPACES):
        if relationship.get("Id") != relationship_id:
            continue
        target = urlsplit(relationship.get("Target", ""))
        if (
            relationship.get("TargetMode", "Internal") != "Internal"
            or target.scheme
            or target.netloc
            or not target.path
        ):
            break
        path = unquote(target.path)
        if path.startswith("/"):
            path = path[1:]
        else:
            path = posixpath.join(directory, path)
        member = posixpath.normpath(path)
        if member == ".." or member.startswith("../"):
            break
        package.getinfo(member)
        return member
    raise ValueError(
        f"No internal part for {part_name} relationship {relationship_id}"
    )


def _slide_part(package: ZipFile, slide_id: str) -> str:
    """Follow the selected slide ID to its part in the package."""
    part_name = "ppt/presentation.xml"
    presentation = read_xml(package, part_name)
    for slide in presentation.findall("p:sldIdLst/p:sldId", NAMESPACES):
        if slide.get("id") == slide_id:
            return resolve_related_part(
                package, part_name, slide.attrib[RELATIONSHIP_ID]
            )
    raise ValueError(f"Slide ID {slide_id} is missing from the snapshot")


def _find_shape(
    tree: Element, shape_id: str, groups: tuple[Element, ...] = ()
) -> tuple[Element, tuple[Element, ...]] | None:
    """Find a shape by its drawing ID and retain the outermost group first."""
    for child in tree:
        properties = child.find("*/p:cNvPr", NAMESPACES)
        if properties is not None and properties.get("id") == shape_id:
            return child, groups
        if child.tag == f"{{{NAMESPACES['p']}}}grpSp":
            found = _find_shape(child, shape_id, groups + (child,))
            if found is not None:
                return found
    return None


@contextmanager
def shape_snapshot(
    presentation: NativeObject, slide: NativeObject, shape: NativeObject
) -> Iterator[ShapeSnapshot]:
    """Locate the live slide and shape by their persistent IDs in a copy."""
    slide_id = str(slide.SlideID)
    shape_id = str(shape.Id)
    with temporary_directory(prefix="wpp-snapshot-") as directory:
        path = Path(directory) / "snapshot.pptx"
        presentation.SaveCopyAs(str(path), SPECS["wpp"].formats[".pptx"])
        with ZipFile(path) as package:
            slide_part = _slide_part(package, slide_id)
            slide_xml = read_xml(package, slide_part)
            tree = slide_xml.find("p:cSld/p:spTree", NAMESPACES)
            found = _find_shape(tree, shape_id) if tree is not None else None
            if found is None:
                raise ValueError(
                    f"Shape ID {shape_id} is missing from slide ID {slide_id}"
                )
            element, groups = found
            yield ShapeSnapshot(package, slide_part, element, groups)
