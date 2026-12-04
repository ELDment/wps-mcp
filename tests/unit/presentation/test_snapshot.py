"""Verify shape identity in a fresh presentation snapshot."""

from contextlib import nullcontext
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
from zipfile import ZipFile

import pytest

from wps_mcp.presentation import snapshot
from wps_mcp.presentation.snapshot import (
    NAMESPACES,
    resolve_related_part,
    shape_snapshot,
)


def test_snapshot_follows_slide_relationship_and_nested_shape_id(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(
        snapshot, "temporary_directory", lambda **kwargs: nullcontext(tmp_path)
    )

    def save_copy(path: str, format_id: int) -> None:
        assert format_id == 24
        with ZipFile(path, "w") as package:
            package.writestr(
                "ppt/presentation.xml",
                f"""<presentation xmlns="{NAMESPACES["p"]}"
                                  xmlns:r="{NAMESPACES["r"]}">
                    <sldIdLst>
                        <sldId id="999" r:id="other"/>
                        <sldId id="321" r:id="selected"/>
                    </sldIdLst>
                </presentation>""",
            )
            package.writestr(
                "ppt/_rels/presentation.xml.rels",
                f"""<Relationships xmlns="{NAMESPACES["pr"]}">
                    <Relationship Id="selected" Target="slides/slide9.xml"/>
                    <Relationship Id="external" TargetMode="External"
                                  Target="https://example.org/slide.xml"/>
                </Relationships>""",
            )
            package.writestr(
                "ppt/slides/slide9.xml",
                f"""<sld xmlns="{NAMESPACES["p"]}"><cSld><spTree>
                    <sp><nvSpPr><cNvPr id="5" name="duplicate"/></nvSpPr></sp>
                    <grpSp>
                        <nvGrpSpPr><cNvPr id="6"/></nvGrpSpPr>
                        <sp><nvSpPr>
                            <cNvPr id="7" name="duplicate"/>
                        </nvSpPr></sp>
                    </grpSp>
                </spTree></cSld></sld>""",
            )

    presentation = Mock(SaveCopyAs=Mock(side_effect=save_copy))
    with shape_snapshot(
        presentation, SimpleNamespace(SlideID=321), SimpleNamespace(Id=7)
    ) as selected:
        assert selected.slide_part == "ppt/slides/slide9.xml"
        assert len(selected.groups) == 1
        assert selected.element in selected.groups[0]
        with pytest.raises(ValueError, match="No internal part"):
            resolve_related_part(
                selected.package, "ppt/presentation.xml", "external"
            )
    presentation.SaveCopyAs.assert_called_once_with(
        str(tmp_path / "snapshot.pptx"), 24
    )
