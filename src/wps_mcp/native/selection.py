"""Resolve explicit document identities without foreground heuristics."""

from __future__ import annotations

from collections.abc import Sequence
from os import path
from typing import TYPE_CHECKING

from wps_mcp.errors import DocumentNotFoundError
from wps_mcp.models import NativeObject
from wps_mcp.native.context import CALL_DOCUMENT

if TYPE_CHECKING:
    from wps_mcp.native.session import LocalSession


def document_key(value: str | object) -> str:
    """Normalize document identities using the host filesystem rules."""
    return path.normcase(path.normpath(str(value)))


def select_document(
    documents: Sequence[NativeObject], wanted: str | int | None = None
) -> NativeObject:
    """Select by full path, unique name or one-based collection index."""
    if not documents:
        raise DocumentNotFoundError(
            "No document is open; create or open one first"
        )
    if wanted is None:
        if len(documents) == 1:
            return documents[0]
        raise DocumentNotFoundError(
            "Several documents are open; specify a full path or unique name"
        )
    if isinstance(wanted, int) and not isinstance(wanted, bool):
        if 1 <= wanted <= len(documents):
            return documents[wanted - 1]
        raise DocumentNotFoundError("Document index is out of range")
    if not isinstance(wanted, str) or not wanted.strip():
        raise DocumentNotFoundError(
            "document must be a non-empty name or full path"
        )
    key = document_key(wanted)
    exact = [doc for doc in documents if document_key(doc.FullName) == key]
    if len(exact) == 1:
        return exact[0]
    matches = (
        []
        if path.dirname(wanted)
        else [
            doc
            for doc in documents
            if key
            in {
                document_key(doc.Name),
                document_key(path.splitext(doc.Name)[0]),
            }
        ]
    )
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1 or len(exact) > 1:
        raise DocumentNotFoundError(
            f"Ambiguous document name: {wanted}; specify its full path"
        )
    raise DocumentNotFoundError(f"Requested document is not open: {wanted}")


def select_presentation(
    documents: Sequence[NativeObject],
    selector: str | int,
    document: str | None,
) -> NativeObject:
    """Resolve both selectors against one collection and reject conflicts."""
    candidate = select_document(documents, selector)
    if document is not None:
        requested = select_document(documents, document)
        if document_key(candidate.FullName) != document_key(
            requested.FullName
        ):
            raise ValueError(
                "document conflicts with presentation_index/presentation_name"
            )
    return candidate


def resolve_presentation(
    session: LocalSession,
    presentation_index: int | None = None,
    presentation_name: str | None = None,
    *,
    document: str | None = None,
) -> NativeObject:
    """Bind a WPP selector to one open presentation."""
    selector = presentation_name or presentation_index
    if selector is None:
        return session.get_document(document)
    documents = session.get_documents()
    if presentation_index is not None and not 1 <= presentation_index <= len(
        documents
    ):
        raise ValueError(
            f"Presentation index {presentation_index} out of range "
            f"(1-{len(documents)})"
        )
    return select_presentation(
        documents, selector, document or CALL_DOCUMENT.get()
    )
