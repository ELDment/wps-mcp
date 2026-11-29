"""Verify presentation contracts using deterministic native stand-ins."""

from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pytest
from PIL import Image
from pydantic import ValidationError

from wps_mcp.documents import exports as document_exports
from wps_mcp.documents.models import ExportInput, PreviewInput
from wps_mcp.errors import WpsError
from wps_mcp.models import DocumentInput, JsonObject
from wps_mcp.native.context import CALL_DOCUMENT
from wps_mcp.native.selection import select_document
from wps_mcp.native.slide_order import SlideOrders, copy_documents
from wps_mcp.presentation import access, placeholders, sections, slides
from wps_mcp.presentation import application as app
from wps_mcp.presentation import documents as presentation_document
from wps_mcp.presentation import exports as presentation_export


class NativeSlides:
    """Model index shifts while exposing the native collection's methods."""

    def __init__(
        self, count: int, clipboard: dict[str, Mock] | None = None
    ) -> None:
        self.items: list[Mock] = []
        self.clipboard = clipboard if clipboard is not None else {}
        self.next_id = 101
        self.native = Mock(side_effect=self.item)
        self.native.Item.side_effect = self.item
        self.native.FindBySlideID.side_effect = self.find
        self.native.Paste.side_effect = self.paste
        for _ in range(count):
            self.insert(len(self.items) + 1)

    def item(self, index: int) -> Mock:
        return self.items[index - 1]

    def find(self, slide_id: int) -> Mock | None:
        return next((s for s in self.items if s.SlideID == slide_id), None)

    def refresh(self) -> None:
        self.native.Count = len(self.items)
        for index, slide in enumerate(self.items, 1):
            slide.SlideIndex = index

    def insert(self, index: int, source: Mock | None = None) -> Mock:
        slide = Mock()
        slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = ""
        slide.SlideID = self.next_id
        slide.content = (
            source.content if source is not None else f"content-{self.next_id}"
        )
        self.next_id += 1
        self.items.insert(index - 1, slide)
        self.refresh()

        def move(position: int | None = None, **options: int) -> None:
            destination = options.get("toPos", position)
            assert destination is not None
            if slide.SlideIndex < destination:
                destination -= 1
            self.items.remove(slide)
            self.items.insert(destination - 1, slide)
            self.refresh()

        def delete() -> None:
            self.items.remove(slide)
            self.refresh()

        def duplicate() -> Mock:
            copied = self.insert(slide.SlideIndex + 1, slide)
            return Mock(return_value=copied)

        def copy() -> None:
            self.clipboard["slide"] = slide

        slide.MoveTo.side_effect = move
        slide.Delete.side_effect = delete
        slide.Duplicate.side_effect = duplicate
        slide.Copy.side_effect = copy
        return slide

    def paste(self, index: int | None = None) -> Mock:
        copied = self.insert(
            index if index is not None else len(self.items) + 1,
            self.clipboard["slide"],
        )
        return Mock(return_value=copied)


def observe_slides(
    orders: SlideOrders, session: Mock, deck: Mock
) -> JsonObject:
    params = slides.PresentationInput(document=deck.FullName)
    return orders.run(
        session,
        "wps_ppt_slides/list",
        params,
        lambda: slides.list_slides(params),
    )


@pytest.fixture
def native_session(monkeypatch: pytest.MonkeyPatch) -> SimpleNamespace:
    store = NativeSlides(5)
    document = Mock()
    document.Name = "source.pptx"
    document.FullName = "C:\\decks\\source.pptx"
    document.Slides = store.native
    document.Windows.Count = 0
    documents = [document]
    application = Mock()
    application.Presentations = Mock(
        side_effect=lambda index: documents[index - 1]
    )
    application.Presentations.Count = len(documents)
    session = SimpleNamespace(
        documents=documents,
        store=store,
        target_name=None,
        get_documents=Mock(side_effect=lambda: list(documents)),
        get_document=Mock(
            side_effect=lambda value=None: select_document(documents, value)
        ),
        get_application=Mock(return_value=application),
        get_window=Mock(return_value=None),
    )
    for module in (
        access,
        app,
        presentation_document,
        slides,
        placeholders,
        presentation_export,
        sections,
    ):
        monkeypatch.setattr(module, "get_session", Mock(return_value=session))
    return session


@pytest.mark.parametrize(
    "options",
    [
        {},
        {"slide_index": 1, "slide_indices": [2]},
        {"slide_indices": []},
        {"slide_indices": [0]},
        {"slide_ids": []},
        {"slide_id": 101, "slide_indices": [1]},
        {"slide_ids": [101], "from_index": 1, "to_index": 1},
        {"from_index": 2},
        {"from_index": 3, "to_index": 2},
    ],
)
def test_delete_rejects_ambiguous_or_invalid_selection(
    options: JsonObject,
) -> None:
    with pytest.raises(ValidationError):
        slides.DeleteSlideInput(**options)


def test_explicit_document_cannot_conflict_with_index(
    native_session: SimpleNamespace,
) -> None:
    other = Mock(Name="other.pptx", FullName="C:\\decks\\other.pptx")
    native_session.documents.append(other)
    with pytest.raises(ValueError, match="conflicts"):
        slides.list_slides(
            slides.PresentationInput(
                presentation_index=1, document=other.FullName
            )
        )


def test_source_presentation_may_differ_from_call_document(
    native_session: SimpleNamespace,
) -> None:
    other = Mock(Name="other.pptx", FullName="C:\\decks\\other.pptx")
    native_session.documents.append(other)
    token = CALL_DOCUMENT.set(other.FullName)
    try:
        source, destination = copy_documents(
            Mock(wraps=native_session),
            slides.CopySlideInput(source_presentation_index=1, slide_index=1),
        )
        assert source is native_session.documents[0]
        assert destination is other
        with pytest.raises(ValueError, match="conflicts"):
            slides.list_slides(slides.PresentationInput(presentation_index=1))
    finally:
        CALL_DOCUMENT.reset(token)


def test_delete_uses_original_indices_and_keeps_one_slide(
    native_session: SimpleNamespace,
) -> None:
    result = slides.delete_slide(
        slides.DeleteSlideInput(slide_indices=[2, 4, 2])
    )
    assert result["deleted_indices"] == [2, 4]
    assert result["deleted_slide_ids"] == [102, 104]
    assert [slide.SlideID for slide in native_session.store.items] == [
        101,
        103,
        105,
    ]
    with pytest.raises(ValueError, match="Cannot delete every slide"):
        slides.delete_slide(slides.DeleteSlideInput(from_index=1, to_index=3))
    assert len(native_session.store.items) == 3


@pytest.mark.parametrize(
    "change", ["reported_index", "final_order", "same_id", "interrupted"]
)
def test_inconsistent_list_blocks_indices_until_a_successful_refresh(
    native_session: SimpleNamespace, change: str
) -> None:
    session = Mock(wraps=native_session)
    deck = native_session.documents[0]
    store = native_session.store
    orders = SlideOrders()
    first, second = store.items[:2]

    def read(index: int) -> Mock:
        if change == "interrupted" and index == 2:
            raise IndexError("Page disappeared during enumeration")
        page = store.item(index)
        if change == "reported_index" and index in (1, 2):
            store.items[:2] = reversed(store.items[:2])
            store.refresh()
            if index == 2:
                return store.item(index)
        if change == "final_order" and index == len(store.items):
            store.items[:2] = [second, first]
            store.refresh()
        return page

    if change == "same_id":
        second.SlideID = first.SlideID
    store.native.side_effect = read
    with pytest.raises(
        IndexError if change == "interrupted" else WpsError,
        match="Page disappeared"
        if change == "interrupted"
        else "Refresh the list",
    ):
        observe_slides(orders, session, deck)

    store.native.side_effect = store.item
    second.SlideID = 102
    edit = slides.SetSlideHiddenInput(slide_index=2, hidden=True)
    with pytest.raises(WpsError, match="Refresh the list"):
        orders.run(
            session,
            "wps_ppt_slides/set_hidden",
            edit,
            lambda: slides.set_slide_hidden(edit),
        )
    listing = observe_slides(orders, session, deck)
    target = store.find(listing["slides"][1]["slide_id"])
    orders.run(
        session,
        "wps_ppt_slides/set_hidden",
        edit,
        lambda: slides.set_slide_hidden(edit),
    )
    assert target is not None and target.SlideShowTransition.Hidden == -1


def test_list_uses_the_deck_bound_before_enumeration(
    native_session: SimpleNamespace,
) -> None:
    first = native_session.documents[0]
    second = Mock(FullName="other.pptx", Slides=NativeSlides(1).native)
    native_session.documents.append(second)
    params = slides.PresentationInput(presentation_index=2)
    orders = SlideOrders()

    def read() -> JsonObject:
        native_session.documents.reverse()
        return slides.list_slides(params)

    result = orders.run(
        Mock(wraps=native_session), "wps_ppt_slides/list", params, read
    )
    assert result["full_name"] == second.FullName
    assert slides.list_slides(params)["full_name"] == first.FullName


def test_set_hidden_keeps_the_resolved_slide_across_an_insert(
    native_session: SimpleNamespace, monkeypatch: pytest.MonkeyPatch
) -> None:
    store = native_session.store
    first, target = store.items[:2]
    first.SlideShowTransition.Hidden = 0
    target.SlideShowTransition.Hidden = 0
    resolve = slides.SetSlideHiddenInput.resolve_slide

    def insert_after_lookup(
        params: slides.SetSlideHiddenInput, presentation: Mock
    ) -> Mock:
        slide = resolve(params, presentation)
        store.insert(1)
        return slide

    monkeypatch.setattr(
        slides.SetSlideHiddenInput, "resolve_slide", insert_after_lookup
    )
    result = slides.set_slide_hidden(
        slides.SetSlideHiddenInput(slide_id=target.SlideID, hidden=True)
    )
    assert result["slide_index"] == 3
    assert target.SlideShowTransition.Hidden == -1
    assert first.SlideShowTransition.Hidden == 0


def test_delete_by_id_survives_an_insert_and_rejects_the_deleted_id(
    native_session: SimpleNamespace,
) -> None:
    store = native_session.store
    store.insert(1)
    result = slides.delete_slide(slides.DeleteSlideInput(slide_id=102))
    assert result["deleted_index"] == 3
    remaining = list(store.items)
    with pytest.raises(ValueError, match="Slide ID 102"):
        slides.delete_slide(slides.DeleteSlideInput(slide_ids=[101, 102]))
    assert store.items == remaining


@pytest.mark.parametrize("operation", ["set_hidden", "delete"])
@pytest.mark.parametrize("remove_target", [False, True])
def test_index_write_keeps_the_slide_verified_before_a_manual_edit(
    native_session: SimpleNamespace, operation: str, remove_target: bool
) -> None:
    store = native_session.store
    target = store.items[1]
    for slide in store.items:
        slide.SlideShowTransition.Hidden = 0
    deck = native_session.documents[0]
    session = Mock(wraps=native_session)
    orders = SlideOrders()
    observe_slides(orders, session, deck)
    edit = slides.SetSlideHiddenInput(slide_index=2, hidden=True)
    delete = slides.DeleteSlideInput(slide_index=2)

    def after_check() -> JsonObject:
        if remove_target:
            target.Delete()
        else:
            store.insert(1).SlideShowTransition.Hidden = 0
        if operation == "delete":
            return slides.delete_slide(delete)
        return slides.set_slide_hidden(edit)

    def run() -> JsonObject:
        return orders.run(
            session,
            f"wps_ppt_slides/{operation}",
            delete if operation == "delete" else edit,
            after_check,
        )

    if remove_target:
        with pytest.raises(WpsError, match="Slide order changed"):
            run()
        assert [s.SlideID for s in store.items] == [101, 103, 104, 105]
    elif operation == "delete":
        assert run()["deleted_slide_ids"] == [102]
        assert [s.SlideID for s in store.items] == [106, 101, 103, 104, 105]
    else:
        assert run()["slide_index"] == 3
        assert target.SlideShowTransition.Hidden == -1
    assert all(
        s.SlideShowTransition.Hidden == 0
        for s in store.items
        if s is not target
    )


def test_add_after_delete_does_not_touch_the_editor_window(
    native_session: SimpleNamespace,
) -> None:
    store = native_session.store
    store.native.Add.side_effect = lambda **kw: store.insert(kw["Index"])
    slides.delete_slide(slides.DeleteSlideInput(from_index=3, to_index=5))
    result = slides.add_slide(slides.AddSlideInput())
    assert result["slide_index"] == 3
    assert [s.SlideID for s in store.items] == [101, 102, result["slide_id"]]
    native_session.get_window.assert_not_called()
    native_session.documents[0].Windows.assert_not_called()


@pytest.mark.parametrize("view_type", [7, 9])
def test_goto_in_thumbnail_views_is_idempotent(
    native_session: SimpleNamespace, view_type: int
) -> None:
    document = native_session.documents[0]
    document.Windows.Count = 1
    window = document.Windows(1)
    window.ViewType = view_type
    window.View.Slide.SlideIndex = 2
    result = slides.goto_slide(slides.SlideInput(slide_index=2))
    assert result["active_slide_index"] == 2
    window.View.GotoSlide.assert_not_called()
    slides.goto_slide(slides.SlideInput(slide_index=3))
    window.View.GotoSlide.assert_called_once_with(3)


@pytest.mark.parametrize("by_id", [False, True])
def test_navigation_reports_a_concurrent_slide_change(
    native_session: SimpleNamespace,
    by_id: bool,
) -> None:
    document = native_session.documents[0]
    document.Windows.Count = 1
    view = document.Windows(1).View

    def navigate(index: int) -> None:
        native_session.store.insert(1)
        view.Slide = document.Slides(index)

    view.GotoSlide.side_effect = navigate
    orders = SlideOrders()
    observe_slides(orders, Mock(wraps=native_session), document)
    params = (
        slides.SlideInput(slide_id=102)
        if by_id
        else slides.SlideInput(slide_index=2)
    )
    with pytest.raises(WpsError, match="changed during navigation"):
        orders.run(
            Mock(wraps=native_session),
            "wps_ppt_slides/goto",
            params,
            lambda: slides.goto_slide(params),
        )
    assert view.Slide.SlideID == 101


@pytest.mark.parametrize("preview", [False, True])
def test_reorder_during_render_discards_pdf_or_preview(
    native_session: SimpleNamespace,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    preview: bool,
) -> None:
    document = native_session.documents[0]
    session = Mock(wraps=native_session, component="wpp")
    monkeypatch.setattr(document_exports, "get_session", lambda _: session)
    orders = SlideOrders()
    observe_slides(orders, session, document)

    def render(path: str, *_args: object, **_options: object) -> None:
        native_session.store.insert(1)
        Path(path).write_bytes(b"%PDF-staged")

    document.ExportAsFixedFormat.side_effect = render
    target = tmp_path / "selection.pdf"
    with pytest.raises(WpsError, match="Slide order changed"):
        if preview:
            params = PreviewInput(component="wpp", page_index=2)
            orders.run(
                session,
                "wps_documents/preview",
                params,
                lambda: document_exports.preview_document(params),
            )
        else:
            export = ExportInput(
                component="wpp",
                file_path=str(target),
                slide_range_start=2,
                slide_range_end=2,
            )
            orders.run(
                session,
                "wps_documents/export_pdf",
                export,
                lambda: document_exports.export_pdf(export),
            )
    assert not target.exists()


def test_move_noncontiguous_slides_preserves_relative_order(
    native_session: SimpleNamespace,
) -> None:
    result = slides.move_slide(
        slides.MoveSlideInput(slide_indices=[5, 1, 4], new_position=2)
    )
    assert result["moved_slide_ids"] == [101, 104, 105]
    assert [slide.SlideID for slide in native_session.store.items] == [
        102,
        101,
        104,
        105,
        103,
    ]


@pytest.mark.parametrize("listed", [False, True])
@pytest.mark.parametrize("by_id", [False, True])
def test_move_one_slide_checks_only_the_source_and_destination(
    native_session: SimpleNamespace, by_id: bool, listed: bool
) -> None:
    store = NativeSlides(200)
    deck = native_session.documents[0]
    deck.Slides = store.native
    orders = SlideOrders()
    session = Mock(wraps=native_session)
    if listed:
        observe_slides(orders, session, deck)
    store.native.reset_mock()
    store.native.FindBySlideID.side_effect = lambda _: None
    moved = store.items[198]
    params = (
        slides.MoveSlideInput(slide_id=moved.SlideID, new_position=200)
        if by_id
        else slides.MoveSlideInput(slide_index=199, new_position=200)
    )
    orders.run(
        session,
        "wps_ppt_slides/move",
        params,
        lambda: slides.move_slide(params),
    )
    assert store.items[-1] is moved
    assert sum(slide.MoveTo.call_count for slide in store.items) == 1
    fallback = by_id and not listed
    assert store.native.FindBySlideID.call_count == int(fallback)
    assert store.native.Item.call_count == 0
    assert store.native.call_count <= (200 if fallback else 8)


@pytest.mark.parametrize(
    "selection", [{"slide_index": 1}, {"slide_ids": [101, 102]}]
)
@pytest.mark.parametrize("during_move", [False, True])
def test_move_detects_replaced_destination_neighbor(
    native_session: SimpleNamespace, during_move: bool, selection: JsonObject
) -> None:
    orders = SlideOrders()
    session = Mock(wraps=native_session)
    deck = native_session.documents[0]
    store = native_session.store
    observe_slides(orders, session, deck)
    page = store.items[0]
    original_move = page.MoveTo.side_effect

    def swap_neighbors() -> None:
        store.items[2:4] = reversed(store.items[2:4])
        store.refresh()

    def move(position: int) -> None:
        swap_neighbors()
        original_move(position)

    if during_move:
        page.MoveTo.side_effect = move
    else:
        swap_neighbors()
    params = slides.MoveSlideInput.model_validate(
        {"new_position": 3, **selection}
    )
    with pytest.raises(WpsError, match="Slide order changed"):
        orders.run(
            session,
            "wps_ppt_slides/move",
            params,
            lambda: slides.move_slide(params),
        )
    assert page.MoveTo.call_count == int(during_move)


def test_listed_indices_reject_external_moves_and_follow_local_edits(
    native_session: SimpleNamespace,
) -> None:
    session = Mock(wraps=native_session)
    deck = native_session.documents[0]
    observed = SlideOrders()

    empty = DocumentInput()
    edit = slides.SlideInput(slide_index=2)
    write = Mock()
    observe_slides(observed, session, deck)
    deck.Slides.reset_mock()
    observed.run(session, "wps_ppt_shapes/delete", edit, write)
    deck.Slides.assert_called_once_with(2)
    native_session.store.insert(1)
    with pytest.raises(WpsError, match="Refresh the list"):
        observed.run(session, "wps_ppt_shapes/delete", edit, write)
    write.assert_called_once_with()
    observe_slides(observed, session, deck)
    insert = slides.AddSlideInput(position=1)

    def insert_first() -> JsonObject:
        slide = native_session.store.insert(1)
        return {"slides": [{"slide_index": 1, "slide_id": slide.SlideID}]}

    observed.run(
        session,
        "wps_ppt_slides/add",
        insert,
        insert_first,
    )
    observed.run(session, "wps_ppt_shapes/delete", edit, write)
    assert write.call_count == 2
    observed.run(
        session,
        "wps_documents/close",
        empty,
        lambda: {"closed": deck.FullName},
    )
    native_session.store.insert(1)
    observed.run(session, "wps_ppt_shapes/delete", edit, write)
    assert write.call_count == 3


def test_local_append_does_not_acknowledge_concurrent_insert(
    native_session: SimpleNamespace,
) -> None:
    session = Mock(wraps=native_session)
    store = native_session.store
    deck = native_session.documents[0]
    orders = SlideOrders()
    observe_slides(orders, session, deck)

    def append() -> JsonObject:
        page = store.insert(len(store.items) + 1)
        reply = {
            "slides": [
                {"slide_index": page.SlideIndex, "slide_id": page.SlideID}
            ]
        }
        store.insert(1)
        return reply

    result = orders.run(
        session, "wps_ppt_slides/add", slides.AddSlideInput(), append
    )
    assert result["slides"][0]["slide_id"] == store.items[-1].SlideID
    delete = Mock()
    with pytest.raises(WpsError, match="Refresh the list"):
        orders.run(
            session,
            "wps_ppt_slides/delete",
            slides.DeleteSlideInput(slide_index=1),
            delete,
        )
    delete.assert_not_called()


def test_reported_structure_edits_advance_the_observed_order(
    native_session: SimpleNamespace,
) -> None:
    session = Mock(wraps=native_session, target_name=None)
    deck = native_session.documents[0]
    orders = SlideOrders()
    observe_slides(orders, session, deck)
    actions = [
        ("copy", slides.CopySlideInput(slide_id=101), slides.copy_slide),
        (
            "duplicate",
            slides.DuplicateSlideInput(slide_index=2),
            slides.duplicate_slide,
        ),
        (
            "move",
            slides.MoveSlideInput(slide_id=101, new_position=3),
            slides.move_slide,
        ),
        (
            "delete",
            slides.DeleteSlideInput(slide_indices=[1, 3]),
            slides.delete_slide,
        ),
    ]
    for name, params, action in actions:
        orders.run(
            session,
            f"wps_ppt_slides/{name}",
            params,
            lambda params=params, action=action: action(params),
        )
        assert list(orders.observed.values()) == [
            tuple(page.SlideID for page in native_session.store.items)
        ]


@pytest.mark.parametrize(
    "selection",
    [
        {"slide_index": 2},
        {"slide_indices": [2]},
        {"from_index": 2, "to_index": 2},
        {"from_index": 1, "to_index": 3},
    ],
)
def test_image_export_checks_every_selected_page(
    native_session: SimpleNamespace, tmp_path: Path, selection: JsonObject
) -> None:
    session = Mock(wraps=native_session)
    deck = native_session.documents[0]
    store = native_session.store
    orders = SlideOrders()
    observe_slides(orders, session, deck)
    store.insert(2)
    store.items.pop(2)
    store.refresh()
    params = presentation_export.ExportImagesInput.model_validate(
        {"output_dir": str(tmp_path / "images"), **selection}
    )
    with pytest.raises(WpsError, match="Refresh the list"):
        orders.run(
            session,
            "wps_ppt_export/images",
            params,
            lambda: presentation_export.export_images(params),
        )
    assert not (tmp_path / "images").exists()


def test_image_export_rejects_unbounded_range_before_allocating(
    native_session: SimpleNamespace, tmp_path: Path
) -> None:
    params = presentation_export.ExportImagesInput(
        output_dir=str(tmp_path), from_index=1, to_index=10**30
    )
    with pytest.raises(ValueError, match="within 1-5"):
        presentation_export.export_images(params)


def test_copy_validates_the_listed_source_and_never_rebases_stale_indices(
    native_session: SimpleNamespace,
) -> None:
    orders = SlideOrders()
    session = Mock(wraps=native_session)
    src = native_session.documents[0]
    dest = Mock(Name="dest.pptx", FullName=r"C:\decks\dest.pptx")
    dest.Slides = NativeSlides(1).native
    native_session.documents.append(dest)
    observe_slides(orders, session, src)
    native_session.store.insert(1)
    copy = slides.CopySlideInput(
        source_presentation_index=1,
        document=dest.FullName,
        slide_index=2,
    )
    write = Mock()
    with pytest.raises(WpsError, match="Slide order changed"):
        orders.run(session, "wps_ppt_slides/copy", copy, write)
    write.assert_not_called()


def test_copy_keeps_bound_documents_when_the_open_list_changes(
    native_session: SimpleNamespace,
) -> None:
    source = native_session.documents[0]
    target_store = NativeSlides(1, native_session.store.clipboard)
    target = Mock(Name="target.pptx", FullName=r"C:\decks\target.pptx")
    target.Slides = target_store.native
    native_session.documents.append(target)
    session = Mock(wraps=native_session, target_name=None)
    orders = SlideOrders()
    observe_slides(orders, session, source)
    native_session.get_documents.reset_mock()
    params = slides.CopySlideInput(
        source_presentation_index=1, to_presentation_index=2, slide_index=4
    )

    def copy_after_reorder() -> JsonObject:
        native_session.documents.reverse()
        return slides.copy_slide(params)

    result = orders.run(
        session, "wps_ppt_slides/copy", params, copy_after_reorder
    )
    assert result["source_presentation"] == source.Name
    assert result["target_presentation"] == target.Name
    assert target_store.items[-1].content == "content-104"
    native_session.get_documents.assert_called_once_with()


def test_copy_rejects_conflicting_destination_before_native_write(
    native_session: SimpleNamespace,
) -> None:
    source = native_session.documents[0]
    target = Mock(Name="target.pptx", FullName=r"C:\decks\target.pptx")
    native_session.documents.append(target)
    session = Mock(wraps=native_session, target_name=None)
    orders = SlideOrders()
    observe_slides(orders, session, source)
    params = slides.CopySlideInput(
        document=source.FullName, to_presentation_index=2, slide_id=101
    )
    write = Mock()
    with pytest.raises(ValueError, match="document conflicts"):
        orders.run(session, "wps_ppt_slides/copy", params, write)
    write.assert_not_called()


def test_move_by_ids_preserves_document_order(
    native_session: SimpleNamespace,
) -> None:
    result = slides.move_slide(
        slides.MoveSlideInput(slide_ids=[105, 101, 104], new_position=2)
    )
    assert result["moved_slide_ids"] == [101, 104, 105]
    assert [s.SlideID for s in native_session.store.items][1:4] == [
        101,
        104,
        105,
    ]


def test_move_rejects_impossible_block_before_mutation(
    native_session: SimpleNamespace,
) -> None:
    with pytest.raises(ValueError, match="out of range"):
        slides.move_slide(
            slides.MoveSlideInput(slide_indices=[1, 3, 5], new_position=4)
        )
    assert [slide.SlideID for slide in native_session.store.items] == [
        101,
        102,
        103,
        104,
        105,
    ]


@pytest.mark.parametrize(
    ("insert_at", "first"), [(1, 1), (4, 4), (None, 5), (-1, 6), (6, 6)]
)
def test_duplicate_batch_keeps_source_identity_and_destination(
    native_session: SimpleNamespace, insert_at: int | None, first: int
) -> None:
    result = slides.duplicate_slide(
        slides.DuplicateSlideInput(slide_index=4, insert_at=insert_at, count=3)
    )
    copies = native_session.store.items[first - 1 : first + 2]
    assert result["new_slide_indices"] == list(range(first, first + 3))
    assert result["new_slide_ids"] == [slide.SlideID for slide in copies]
    assert [slide.content for slide in copies] == ["content-104"] * 3
    assert native_session.store.find(104).SlideIndex == (
        7 if first <= 4 else 4
    )


@pytest.mark.parametrize(
    "stage", ["before_copy", "during_copy", "during_move", "missed_move"]
)
def test_positioned_duplicate_stops_at_changed_neighbors(
    native_session: SimpleNamespace, stage: str
) -> None:
    session = Mock(wraps=native_session)
    store = native_session.store
    source = store.item(1)
    orders = SlideOrders()
    observe_slides(orders, session, native_session.documents[0])
    options = slides.DuplicateSlideInput(slide_id=101, insert_at=4, count=2)

    def swap_neighbors() -> None:
        left = store.find(103).SlideIndex - 1
        right = store.find(104).SlideIndex - 1
        store.items[left], store.items[right] = (
            store.items[right],
            store.items[left],
        )
        store.refresh()

    def duplicate() -> Mock:
        page = store.insert(source.SlideIndex + 1, source)
        if stage == "during_copy":
            swap_neighbors()
        if stage == "during_move":
            move = page.MoveTo.side_effect

            def move_during_reorder(position: int) -> None:
                swap_neighbors()
                move(position)

            page.MoveTo.side_effect = move_during_reorder
        if stage == "missed_move":
            page.MoveTo.side_effect = None
        return Mock(return_value=page)

    def write() -> JsonObject:
        if stage == "before_copy":
            swap_neighbors()
        return slides.duplicate_slide(options)

    source.Duplicate.side_effect = duplicate
    with pytest.raises(
        WpsError, match="Duplicate destination changed"
    ) as error:
        orders.run(session, "wps_ppt_slides/duplicate", options, write)
    created = [] if stage == "before_copy" else [106]
    assert f"Created slide IDs: {created}" in str(error.value)
    assert source.Duplicate.call_count == len(created)
    if stage == "during_copy":
        store.find(106).MoveTo.assert_not_called()
    edit = slides.DeleteSlideInput(slide_index=1)
    with pytest.raises(WpsError, match="Refresh the list"):
        orders.run(session, "wps_ppt_slides/delete", edit, Mock())


def test_rejected_move_preserves_an_unchanged_order(
    native_session: SimpleNamespace,
) -> None:
    session = Mock(wraps=native_session)
    orders = SlideOrders()
    observe_slides(orders, session, native_session.documents[0])
    invalid = slides.MoveSlideInput(slide_index=1, new_position=6)
    with pytest.raises(ValueError, match="out of range"):
        orders.run(
            session,
            "wps_ppt_slides/move",
            invalid,
            lambda: slides.move_slide(invalid),
        )
    edit = slides.DeleteSlideInput(slide_index=2)
    result = orders.run(
        session,
        "wps_ppt_slides/delete",
        edit,
        lambda: slides.delete_slide(edit),
    )
    assert result["deleted_slide_ids"] == [102]


def test_copy_within_presentation_anchors_sources_by_id(
    native_session: SimpleNamespace,
) -> None:
    result = slides.copy_slide(
        slides.CopySlideInput(slide_indices=[4, 2], insert_at=1)
    )
    assert result["new_slide_indices"] == [1, 2]
    assert result["new_slide_ids"] == [
        slide.SlideID for slide in native_session.store.items[:2]
    ]
    assert [slide.content for slide in native_session.store.items[:2]] == [
        "content-104",
        "content-102",
    ]


def test_copy_to_explicit_document_leaves_both_windows_alone(
    native_session: SimpleNamespace,
) -> None:
    source = native_session.documents[0]
    target_store = NativeSlides(1, native_session.store.clipboard)
    target = Mock(Name="target.pptx", FullName="C:\\decks\\target.pptx")
    target.Slides = target_store.native
    target.Windows.Count = 1
    native_session.documents.append(target)
    native_session.get_application().Presentations.Count = 2
    result = slides.copy_slide(
        slides.CopySlideInput(
            source_presentation_index=1,
            document=target.FullName,
            slide_id=104,
        )
    )
    assert target_store.items[1].content == "content-104"
    assert result["target_presentation"] == "target.pptx"
    source.Windows.assert_not_called()
    target.Windows.assert_not_called()
    with pytest.raises(ValueError, match="Slide ID 999"):
        slides.copy_slide(
            slides.CopySlideInput(
                source_presentation_index=1,
                document=target.FullName,
                slide_ids=[104, 999],
            )
        )
    assert len(target_store.items) == 2


def test_preview_cleans_temporary_directory_after_invalid_output(
    native_session: SimpleNamespace,
) -> None:
    exported: list[Path] = []

    def export(file_path: str, image_format: str) -> None:
        exported.append(Path(file_path))
        Path(file_path).write_bytes(b"not a png")

    native_session.store.items[0].Export.side_effect = export
    with pytest.raises(OSError, match="image"):
        presentation_export.get_slide_preview(
            presentation_export.GetSlidePreviewInput(slide_index=1)
        )
    assert exported and not exported[0].parent.exists()


def test_preview_returns_bytes_and_preserves_explicit_target(
    native_session: SimpleNamespace,
) -> None:
    buffer = BytesIO()
    with Image.new("RGB", (8, 8), "blue") as image:
        image.save(buffer, format="PNG")
    payload = buffer.getvalue()

    def export(file_path: str, image_format: str) -> None:
        Path(file_path).write_bytes(payload)

    native_session.store.items[0].Export.side_effect = export
    document = native_session.documents[0].FullName
    assert (
        presentation_export.get_slide_preview(
            presentation_export.GetSlidePreviewInput(document=document)
        )
        == payload
    )
    native_session.get_document.assert_called_once_with(document)


def test_placeholder_reports_collection_index_and_prefers_exact_type(
    native_session: SimpleNamespace,
) -> None:
    centered = Mock()
    centered.PlaceholderFormat.Type = 3
    title = Mock()
    title.PlaceholderFormat.Type = 1
    collection = Mock(
        side_effect=lambda index: [centered, title][index - 1], Count=2
    )
    slide = native_session.store.items[0]
    slide.Shapes.Placeholders = collection
    assert placeholders.resolve_placeholder(slide, None, "title") == (2, title)
    title.HasTextFrame = False
    title.Name = "title"
    title.Left, title.Top, title.Width, title.Height, title.Rotation = (
        1,
        2,
        3,
        4,
        0,
    )
    result = placeholders.get_placeholder(
        placeholders.GetPlaceholderInput(
            slide_index=1,
            placeholder_type="title",
        )
    )
    assert result["placeholder"]["index"] == 2
    assert result["placeholder"]["type"] == 1


def test_placeholder_normalizes_crlf_without_doubling_paragraphs(
    native_session: SimpleNamespace,
) -> None:
    placeholder = Mock(HasTextFrame=True)
    slide = native_session.store.items[0]
    slide.Shapes.Placeholders = Mock(return_value=placeholder, Count=1)
    placeholders.set_placeholder_text(
        placeholders.SetPlaceholderTextInput(
            slide_index=1,
            placeholder_index=1,
            text="  first\r\nsecond\nthird  ",
        )
    )
    assert placeholder.TextFrame.TextRange.Text == "  first\rsecond\rthird  "


def test_properties_use_snake_case_keys_and_preserve_whitespace(
    native_session: SimpleNamespace,
) -> None:
    result = presentation_document.set_properties(
        presentation_document.SetPropertiesInput(title="  Title  ")
    )
    assert result["set_names"] == ["title"]
    assert (
        native_session.documents[0].BuiltInDocumentProperties("Title").Value
        == "  Title  "
    )


def test_section_invalid_destination_does_not_mutate(
    native_session: SimpleNamespace,
) -> None:
    section_properties = native_session.documents[0].SectionProperties
    section_properties.Count = 2
    with pytest.raises(ValueError, match="destination"):
        sections.manage_section(
            sections.ManageSectionInput(
                section_index=1,
                action="move",
                move_to_index=3,
            )
        )
    section_properties.Move.assert_not_called()


@pytest.mark.parametrize("inside_native_call", [False, True])
def test_section_reports_the_slide_where_it_was_added(
    native_session: SimpleNamespace, inside_native_call: bool
) -> None:
    deck = native_session.documents[0]
    store = native_session.store
    sections_api = deck.SectionProperties
    sections_api.Count = 0
    orders = SlideOrders()
    observe_slides(orders, Mock(wraps=native_session), deck)

    def add(position: int, name: str) -> int:
        if inside_native_call:
            store.insert(1)
        sections_api.FirstSlide.return_value = position
        return 1

    sections_api.AddBeforeSlide.side_effect = add
    params = sections.AddSectionInput(name="New", slide_index=2)

    def edit() -> JsonObject:
        if not inside_native_call:
            store.insert(1)
        return sections.add_section(params)

    def run() -> JsonObject:
        return orders.run(
            Mock(wraps=native_session), "wps_ppt_sections/add", params, edit
        )

    if inside_native_call:
        with pytest.raises(WpsError, match="unexpected slide"):
            run()
    else:
        assert run()["slide_index"] == 3
        sections_api.AddBeforeSlide.assert_called_once_with(3, "New")


def test_empty_sections_have_null_slide_boundaries(
    native_session: SimpleNamespace,
) -> None:
    section_properties = native_session.documents[0].SectionProperties
    section_properties.Count = 1
    section_properties.FirstSlide.return_value = -1
    section_properties.SlidesCount.return_value = 0
    result = sections.list_sections(DocumentInput())
    section = result["sections"][0]
    assert section["first_slide"] is None and section["last_slide"] is None
    assert section["empty"] is True


def test_missing_templates_directory_raises(tmp_path: Path) -> None:
    with pytest.raises(NotADirectoryError):
        presentation_document.list_templates(
            presentation_document.ListTemplatesInput(
                templates_dir=str(tmp_path / "missing"),
            )
        )


def test_template_discovery_includes_uppercase_extensions(
    tmp_path: Path,
) -> None:
    (tmp_path / "b.POTX").write_bytes(b"template")
    (tmp_path / "a.dpt").write_bytes(b"template")
    (tmp_path / "skip.pptx").write_bytes(b"presentation")
    result = presentation_document.list_templates(
        presentation_document.ListTemplatesInput(templates_dir=str(tmp_path))
    )
    assert [template["name"] for template in result["templates"]] == ["a", "b"]


@pytest.mark.parametrize(
    "layout, expected", [("blank", "blank"), ("12", None)]
)
def test_layout_name_normalization_does_not_mutate_input(
    layout: str,
    expected: str | None,
) -> None:
    data = {"layout": layout}
    params = slides.AddSlideInput.model_validate(data)
    assert params.layout_name == expected
    assert data == {"layout": layout}


@pytest.mark.parametrize("listed", [False, True])
@pytest.mark.parametrize("interrupted_add", [1, 2])
def test_add_reports_created_ids_when_the_gap_changes_during_insertion(
    native_session: SimpleNamespace, listed: bool, interrupted_add: int
) -> None:
    store = native_session.store
    orders = SlideOrders()
    session = Mock(wraps=native_session)
    if listed:
        observe_slides(orders, session, native_session.documents[0])
    created_ids: list[int] = []

    def add(**options: int) -> Mock:
        if store.native.Add.call_count == interrupted_add:
            store.insert(1)
        slide = store.insert(options["Index"])
        created_ids.append(slide.SlideID)
        return slide

    store.native.Add.side_effect = add
    params = slides.AddSlideInput(position=2, count=3)
    with pytest.raises(WpsError, match="Add destination changed") as failure:
        orders.run(
            session,
            "wps_ppt_slides/add",
            params,
            lambda: slides.add_slide(params),
        )
    assert store.native.Add.call_count == interrupted_add
    assert f"Created slide IDs: {created_ids}" in str(failure.value)
    assert len(created_ids) == interrupted_add


def test_add_checks_the_listed_neighbors_before_the_first_write(
    native_session: SimpleNamespace,
) -> None:
    store = native_session.store
    orders = SlideOrders()
    session = Mock(wraps=native_session)
    observe_slides(orders, session, native_session.documents[0])
    params = slides.AddSlideInput(position=2)

    def after_check() -> JsonObject:
        store.insert(1)
        return slides.add_slide(params)

    with pytest.raises(WpsError, match="Add destination changed"):
        orders.run(session, "wps_ppt_slides/add", params, after_check)
    store.native.Add.assert_not_called()


def test_add_slide_inherits_exact_layout_before_inserting(
    native_session: SimpleNamespace,
) -> None:
    source = native_session.store.items[2]
    source.CustomLayout.Name = "Custom"
    source.Design.Name = "Design"

    def add(**options: object) -> Mock:
        assert options["pCustomLayout"] is source.CustomLayout
        index = options["Index"]
        assert isinstance(index, int)
        created = native_session.store.insert(index)
        created.Layout = 12
        return created

    native_session.store.native.AddSlide.side_effect = add
    result = slides.add_slide(
        slides.AddSlideInput(
            position=1,
            like_slide_index=3,
            layout_name="ignored",
            count=2,
        )
    )
    assert result["slides_created"] == 2
    assert result["layout_name"] == "Custom"
    assert result["design_name"] == "Design"
    assert source.SlideIndex == 5
    native_session.store.native.Add.assert_not_called()


def test_add_slide_ambiguous_layout_prefers_default_master(
    native_session: SimpleNamespace,
) -> None:
    document = native_session.documents[0]
    designs = [Mock(), Mock()]
    for index, design in enumerate(designs):
        design.Name = f"design-{index}"
        design.SlideMaster.Name = f"master-{index}"
        design.SlideMaster.CustomLayouts.Count = 1
        design.SlideMaster.CustomLayouts(1).Name = "Custom"
    document.Designs = Mock(
        side_effect=lambda index: designs[index - 1], Count=2
    )
    document.SlideMaster.Name = "master-1"

    def add(**options: object) -> Mock:
        assert options["pCustomLayout"] is designs[
            1
        ].SlideMaster.CustomLayouts(1)
        index = options["Index"]
        assert isinstance(index, int)
        created = native_session.store.insert(index)
        created.Layout = 12
        return created

    document.Slides.AddSlide.side_effect = add
    result = slides.add_slide(slides.AddSlideInput(layout_name="Custom"))
    assert result["layout_ambiguous"] is True
    assert result["design_name"] == "design-1"
    assert any("design-0" in warning for warning in result["warnings"])


def test_invalid_notes_color_is_rejected_before_text_changes(
    native_session: SimpleNamespace,
) -> None:
    with pytest.raises(ValueError):
        slides.set_slide_notes(
            slides.SetSlideNotesInput(
                slide_index=1,
                notes_text="new text",
                color="invalid",
            )
        )
    native_session.get_document.assert_not_called()


def test_active_window_info_respects_explicit_document(
    native_session: SimpleNamespace,
) -> None:
    document = native_session.documents[0]
    document.Windows.Count = 1
    window = document.Windows(1)
    window.Caption = "Presentation"
    window.ViewType = 9
    window.View.Slide.SlideIndex = 3
    window.Selection.Type = 0
    result = app.get_active_window_info(
        DocumentInput(document=document.FullName)
    )
    assert result["active_slide_index"] == 3
    native_session.get_document.assert_called_once_with(document.FullName)


def test_bound_slide_rejects_a_different_document_with_the_same_slide_id(
    native_session: SimpleNamespace,
) -> None:
    first = native_session.documents[0]
    other_store = NativeSlides(1)
    other = Mock(FullName="other.pptx", Slides=other_store.native)
    for store in (native_session.store, other_store):
        store.items[0].SlideShowTransition.Hidden = 0
    orders = SlideOrders()
    session = Mock(wraps=native_session)
    observe_slides(orders, session, first)
    native_session.get_document.side_effect = [first, other]
    edit = slides.SetSlideHiddenInput(slide_index=1, hidden=True)
    with pytest.raises(WpsError, match="presentation changed"):
        orders.run(
            session,
            "wps_ppt_slides/set_hidden",
            edit,
            lambda: slides.set_slide_hidden(edit),
        )
    assert native_session.store.items[0].SlideShowTransition.Hidden == 0
    assert other_store.items[0].SlideShowTransition.Hidden == 0


@pytest.mark.parametrize("position", [1, 2, 6])
@pytest.mark.parametrize("interrupted_copy", [0, 1])
def test_positioned_copy_stops_at_a_changed_insertion_point(
    native_session: SimpleNamespace, position: int, interrupted_copy: int
) -> None:
    store = native_session.store
    orders = SlideOrders()
    session = Mock(wraps=native_session, target_name=None)
    observe_slides(orders, session, native_session.documents[0])
    source = store.items[interrupted_copy]

    def copy_and_insert() -> None:
        store.clipboard["slide"] = source
        store.insert(1)

    source.Copy.side_effect = copy_and_insert
    params = slides.CopySlideInput(slide_ids=[101, 102], insert_at=position)
    with pytest.raises(WpsError, match=f"after {interrupted_copy} slide"):
        orders.run(
            session,
            "wps_ppt_slides/copy",
            params,
            lambda: slides.copy_slide(params),
        )
    assert store.native.Paste.call_count == interrupted_copy
    assert len(store.items) == 6 + interrupted_copy


def test_positioned_copy_reports_a_change_during_native_paste(
    native_session: SimpleNamespace,
) -> None:
    store = native_session.store

    def paste_after_insert(position: int) -> Mock:
        store.insert(1)
        return store.paste(position)

    store.native.Paste.side_effect = paste_after_insert
    params = slides.CopySlideInput(slide_ids=[101, 102], insert_at=2)
    with pytest.raises(WpsError, match=r"Created slide IDs: \[107\]"):
        slides.copy_slide(params)
    store.native.Paste.assert_called_once_with(2)
    assert store.items[1].SlideID == 107
