"""Guard positional WPP calls against the last slide order a client saw."""

from __future__ import annotations

from collections.abc import Callable, Iterable
from contextlib import suppress
from contextvars import ContextVar
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, TypeVar

from wps_mcp.common.paths import local_path
from wps_mcp.errors import UnknownOutcomeError, WpsError
from wps_mcp.models import InputModel, JsonObject, NativeObject
from wps_mcp.native.context import CALL_DOCUMENT
from wps_mcp.native.objects import read_collection
from wps_mcp.native.selection import (
    document_key,
    resolve_presentation,
    select_document,
    select_presentation,
)

if TYPE_CHECKING:
    from wps_mcp.native.session import LocalSession

T = TypeVar("T")
_CheckedPages = dict[int, tuple[int, NativeObject]]


@dataclass(frozen=True, slots=True)
class _SlideCheck:
    source: str
    pages: _CheckedPages
    destination: str
    destination_order: tuple[int, ...] | None
    copy_documents: tuple[NativeObject, NativeObject] | None


_CHECKED: ContextVar[_SlideCheck | None] = ContextVar(
    "checked_slides", default=None
)
_LISTING: ContextVar[NativeObject | None] = ContextVar(
    "listing_presentation", default=None
)

_REORDERS = {
    "wps_ppt_slides/add",
    "wps_ppt_slides/copy",
    "wps_ppt_slides/delete",
    "wps_ppt_slides/duplicate",
    "wps_ppt_slides/move",
}


def _order(deck: NativeObject) -> tuple[int, ...]:
    return tuple(
        row["SlideID"] for row in read_collection(deck.Slides, ("SlideID",))
    )


def _matches_move_order(
    deck: NativeObject, order: tuple[int, ...], position: int, *, single: bool
) -> bool:
    """Check the destination neighbors, or the whole order for a block."""
    if not single:
        return _order(deck) == order
    slides = deck.Slides
    return slides.Count == len(order) and all(
        slides(index).SlideID == order[index - 1]
        for index in range(
            max(1, position - 1), min(len(order), position + 1) + 1
        )
    )


def _stale() -> WpsError:
    return WpsError(
        "Slide order changed since wps_ppt_slides/list. Refresh the list "
        "before using slide indices, or select a supported target by slide_id."
    )


def _checked_pages(presentation: NativeObject) -> _CheckedPages:
    checked = _CHECKED.get()
    if checked is None:
        return {}
    if checked.source != document_key(presentation.FullName):
        raise WpsError("The selected presentation changed after validation")
    return checked.pages


def checked_destination_order(
    presentation: NativeObject,
) -> tuple[int, ...] | None:
    """Return the listed order after confirming the destination identity."""
    checked = _CHECKED.get()
    if checked is None:
        return None
    if checked.destination != document_key(presentation.FullName):
        raise WpsError("The destination presentation changed after validation")
    return checked.destination_order


def copy_documents(
    session: LocalSession, params: InputModel
) -> tuple[NativeObject, NativeObject]:
    """Bind both copy selectors against the same open-document collection."""
    checked = _CHECKED.get()
    if checked is not None and checked.copy_documents is not None:
        source, destination = checked.copy_documents
        _checked_pages(source)
        return source, destination

    documents = session.get_documents()
    explicit = getattr(params, "document", None) or CALL_DOCUMENT.get()
    fallback = explicit or session.target_name

    def selector(prefix: str) -> str | int | None:
        return getattr(params, f"{prefix}_presentation_name") or getattr(
            params, f"{prefix}_presentation_index"
        )

    destination_selector = selector("to")
    source = select_document(documents, selector("source") or fallback)
    destination = (
        select_document(documents, fallback)
        if destination_selector is None
        else select_presentation(documents, destination_selector, explicit)
    )
    return source, destination


def listing_presentation(
    session: LocalSession, params: InputModel
) -> NativeObject:
    """Use the document bound before enumeration, including indexed lists."""
    deck = _LISTING.get()
    if deck is not None:
        return deck
    return resolve_presentation(
        session,
        getattr(params, "presentation_index", None),
        getattr(params, "presentation_name", None),
        document=getattr(params, "document", None),
    )


def has_bound_slides() -> bool:
    """Report whether the current request was bound to observed pages."""
    checked = _CHECKED.get()
    return checked is not None and bool(checked.pages)


def slide_at(
    presentation: NativeObject, index: int, *, check_bounds: bool = False
) -> NativeObject:
    """Use the verified slide even if its position changed."""
    slides = presentation.Slides
    bound = _checked_pages(presentation).get(index)
    if bound is not None:
        identity, slide = bound
        position = slide.SlideIndex
        if (
            not 1 <= position <= slides.Count
            or slides(position).SlideID != identity
        ):
            raise _stale()
        return slide
    if check_bounds and not 1 <= index <= (total := slides.Count):
        raise ValueError(f"Slide index {index} out of range (1-{total})")
    return slides(index)


def verify_slide_positions(presentation: NativeObject) -> None:
    """Check page positions for index-only native operations."""
    pages = _checked_pages(presentation)
    if not pages:
        return
    slides = presentation.Slides
    count = slides.Count
    for index, (identity, _) in pages.items():
        if index > count or slides(index).SlideID != identity:
            raise _stale()


def _edited_order(
    order: tuple[int, ...], result: JsonObject
) -> tuple[int, ...]:
    """Apply only page identities and positions reported to the caller."""
    if removed := result.get("deleted_slide_ids"):
        removed = set(removed)
        return tuple(value for value in order if value not in removed)
    if moved := result.get("moved_slide_ids"):
        position = result["new_start_position"] - 1
        selected = set(moved)
        rest = tuple(value for value in order if value not in selected)
        if len(rest) + len(moved) != len(order) or not 0 <= position <= len(
            rest
        ):
            return order
        return rest[:position] + tuple(moved) + rest[position:]
    if "slides" in result:
        pairs = [
            (row["slide_index"], row["slide_id"]) for row in result["slides"]
        ]
    else:
        indices = result.get("new_slide_indices", ())
        ids = result.get("new_slide_ids", ())
        if len(indices) != len(ids):
            return order
        pairs = list(zip(indices, ids, strict=True))
    if not pairs:
        return order
    # These tools insert a contiguous block in the observed order.
    start = pairs[0][0] - 1
    if not 0 <= start <= len(order) or any(
        pos != start + offset for offset, (pos, _) in enumerate(pairs, 1)
    ):
        return order
    return order[:start] + tuple(value for _, value in pairs) + order[start:]


class SlideOrders:
    """Keep detached, per-document observations for one WPP session."""

    def __init__(self) -> None:
        # A present key without an order requires a successful refresh.
        self.observed: dict[str, tuple[int, ...] | None] = {}

    def _save_as(
        self, document: NativeObject, file_path: str, call: Callable[[], T]
    ) -> T:
        old = document_key(document.FullName)
        if old not in self.observed:
            return call()
        destination = document_key(local_path(file_path))
        try:
            result = call()
        except Exception as error:
            # A remote save may still adopt the destination after this call.
            actual = None
            if not isinstance(error, UnknownOutcomeError):
                try:
                    actual = document.FullName
                except Exception:
                    pass
            if isinstance(actual, str) and actual.strip():
                self.observed[document_key(actual)] = self.observed.pop(old)
            else:
                self.observed[old] = self.observed[destination] = None
            raise
        assert isinstance(result, dict)
        self.observed[document_key(result["full_name"])] = self.observed.pop(
            old
        )
        return result

    def _check(
        self,
        deck: NativeObject,
        indices: Iterable[int],
        start: int | None,
        end: int | None,
    ) -> _CheckedPages:
        bound: _CheckedPages = {}
        name = document_key(deck.FullName)
        expected = self.observed.get(name)
        if expected is None and name in self.observed:
            raise _stale()
        if expected is not None:
            slides = deck.Slides
            count = slides.Count
            if start is not None or end is not None:
                limit = max(len(expected), count)
                if (end or limit) > limit:
                    raise ValueError(
                        f"Slide range exceeds the slide count ({count})"
                    )
                indices = range(start or 1, (end or limit) + 1)
            for index in indices:
                known = (
                    expected[index - 1]
                    if 1 <= index <= len(expected)
                    else None
                )
                slide = slides(index) if 1 <= index <= count else None
                if known != (slide.SlideID if slide is not None else None):
                    raise _stale()
                if known is None:
                    raise ValueError(
                        f"Slide index {index} out of range (1-{count})"
                    )
                bound[index] = known, slide
        return bound

    def run(
        self,
        session: LocalSession,
        operation: str,
        params: InputModel,
        call: Callable[[], T],
    ) -> T:
        """Check the caller's numeric targets before any native mutation."""
        if operation == "wps_ppt_slides/list":
            deck = listing_presentation(session, params)
            key = document_key(deck.FullName)
            self.observed[key] = None
            listing = _LISTING.set(deck)
            try:
                result = call()
            finally:
                _LISTING.reset(listing)
            assert isinstance(result, dict)
            rows = result["slides"]
            order = tuple(row["slide_id"] for row in rows)
            if (
                document_key(result["full_name"]) != key
                or any(row["index"] != i for i, row in enumerate(rows, 1))
                or len(set(order)) != len(order)
                or result["slides_count"] != len(order)
                or order != _order(deck)
                or deck.Slides.Count != len(order)
            ):
                raise _stale()
            self.observed[key] = order
            return result
        if not self.observed:
            return call()
        if operation == "wps_documents/save" and (
            file_path := getattr(params, "file_path", None)
        ):
            document = session.get_document(getattr(params, "document", None))
            return self._save_as(document, file_path, call)
        if operation in {
            "wps_documents/create",
            "wps_documents/open",
            "wps_documents/close",
        }:
            result = call()
            if isinstance(result, dict):
                name = result.get("full_name") or result.get("closed")
                if name:
                    self.observed.pop(document_key(name), None)
            return result

        def field(key: str) -> Any:
            return getattr(params, key, None)

        indices = list(field("slide_indices") or [])
        indices.extend(
            value
            for key in (
                "slide_index",
                "like_slide_index",
                "src_slide_index",
                "dst_slide_index",
                "page_index",
            )
            if (value := field(key)) is not None
        )
        start = (
            field("from_index")
            or field("slide_range_start")
            or field("start_slide")
        )
        end = (
            field("to_index") or field("slide_range_end") or field("end_slide")
        )
        ranged = start is not None or end is not None
        if not indices and not ranged and operation not in _REORDERS:
            return call()

        copying = operation == "wps_ppt_slides/copy"
        targets = copy_documents(session, params) if copying else None
        if targets is None:
            source = deck = session.get_document(field("document"))
        else:
            source, deck = targets
        name = document_key(deck.FullName)
        expected = self.observed.get(name)
        pages = (
            self._check(source, indices, start, end)
            if indices or ranged
            else {}
        )
        token = _CHECKED.set(
            _SlideCheck(
                document_key(source.FullName), pages, name, expected, targets
            )
        )
        # A copy can intentionally address different source and target decks.
        # Other operations may resolve their implicit document again.
        target = None if copying else CALL_DOCUMENT.set(str(deck.FullName))
        try:
            if operation not in _REORDERS:
                return call()
            positioned = any(
                field(key) not in (None, -1)
                for key in ("position", "insert_at", "new_position")
            )
            if expected is None:
                if positioned and name in self.observed:
                    raise _stale()
                return call()
            move_to = field("new_position")
            single = (
                len(indices) == 1
                or field("slide_id") is not None
                or len(field("slide_ids") or ()) == 1
            )
            if move_to is not None:
                if not _matches_move_order(
                    deck, expected, move_to, single=single
                ):
                    raise _stale()
            elif positioned and _order(deck) != expected:
                raise _stale()
            # A native edit can fail after creating or moving some slides.
            # Publish a replacement order only after the whole edit succeeds.
            self.observed[name] = None
            try:
                result = call()
            except ValueError:
                with suppress(Exception):
                    if _order(deck) == expected:
                        self.observed[name] = expected
                raise
            if isinstance(result, dict):
                updated = _edited_order(expected, result)
                if move_to is not None and not _matches_move_order(
                    deck, updated, move_to, single=single
                ):
                    raise WpsError(
                        "Slide order changed during the move. Inspect the "
                        "destination and refresh the list before moving again."
                    )
                self.observed[name] = updated
            return result
        finally:
            if target is not None:
                CALL_DOCUMENT.reset(target)
            _CHECKED.reset(token)
