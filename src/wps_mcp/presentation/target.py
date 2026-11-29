"""Address a single slide by position or persistent WPS slide ID."""

from typing import Self

from pydantic import ConfigDict, Field, model_validator

from wps_mcp.models import DocumentInput, JsonObject, NativeObject
from wps_mcp.native.objects import slide_by_id
from wps_mcp.native.slide_order import slide_at


def slide_selector_config(
    selectors: tuple[str, ...], *, paired: tuple[str, str] | None = None
) -> ConfigDict:
    """Publish the same non-null choices and paired endpoints as the model."""

    def supplied(name: str) -> JsonObject:
        return {
            "required": [name],
            "properties": {name: {"not": {"type": "null"}}},
        }

    schema: JsonObject = {"oneOf": [supplied(name) for name in selectors]}
    if paired is not None:
        start, end = paired
        schema["if"] = supplied(start)
        schema["then"] = supplied(end)
        schema["else"] = {"properties": {end: {"type": "null"}}}
    return ConfigDict(json_schema_extra=schema)


class SlideTargetInput(DocumentInput):
    """Select one slide in the requested presentation."""

    model_config = slide_selector_config(("slide_index", "slide_id"))

    slide_index: int | None = Field(default=None, ge=1)
    slide_id: int | None = Field(
        default=None, ge=1, description="Stable ID returned by slides/list."
    )

    @model_validator(mode="after")
    def validate_slide_target(self) -> Self:
        """Require exactly one way to address the slide."""
        if (self.slide_index is None) == (self.slide_id is None):
            raise ValueError("Provide exactly one of slide_index or slide_id")
        return self

    def resolve_slide(
        self, presentation: NativeObject, *, check_bounds: bool = False
    ) -> NativeObject:
        """Bind the native slide before reading or changing its content."""
        if self.slide_id is not None:
            return slide_by_id(presentation, self.slide_id)
        index = self.slide_index
        assert index is not None
        return slide_at(presentation, index, check_bounds=check_bounds)
