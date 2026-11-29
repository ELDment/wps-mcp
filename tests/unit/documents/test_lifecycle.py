"""Preserve existing file bytes and never replay failed native writes."""

import http.client
import json
import socket
from collections.abc import Mapping, Set
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Event, Thread
from types import SimpleNamespace
from typing import Any
from unittest.mock import Mock, PropertyMock
from zipfile import ZipFile

import pytest
from pydantic import ValidationError

from wps_mcp.common import files, paths
from wps_mcp.documents import exports as document_export
from wps_mcp.documents import models, service
from wps_mcp.errors import NativeError, UnknownOutcomeError, WpsError
from wps_mcp.native import macos, windows
from wps_mcp.native.components import SPECS
from wps_mcp.native.session import LocalSession
from wps_mcp.native.slide_order import SlideOrders
from wps_mcp.native.worker import StaWorker
from wps_mcp.presentation import documents as presentations
from wps_mcp.presentation import slides


@pytest.fixture
def session(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> SimpleNamespace:
    document = Mock()
    document.Name = "source.docx"
    document.FullName = str(tmp_path / document.Name)
    document.Path = str(tmp_path)
    document.Saved = False
    application = SimpleNamespace(DisplayAlerts=7)
    current = SimpleNamespace(
        component="writer",
        spec=SPECS["writer"],
        target_name=document.FullName,
        get_document=Mock(return_value=document),
        get_documents=Mock(return_value=[document]),
        get_application=Mock(return_value=application),
    )
    current.close_presentation = LocalSession.close_presentation.__get__(
        current
    )
    monkeypatch.setattr(service, "get_session", lambda component: current)
    monkeypatch.setattr(
        document_export, "get_session", lambda component: current
    )
    return current


def test_save_requires_explicit_overwrite(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "existing.docx"
    path.write_bytes(b"original")
    with pytest.raises(ValueError, match="overwrite"):
        service.save_document(
            models.SaveInput(component="writer", file_path=str(path))
        )
    assert path.read_bytes() == b"original"
    session.get_document().SaveAs.assert_not_called()


def test_save_refuses_file_created_after_destination_check(
    monkeypatch: pytest.MonkeyPatch, session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "race.docx"
    document = session.get_document()
    document.Saved = True
    original_target = session.target_name
    destination = service.destination

    def race_after_check(
        file_path: str,
        extensions: Mapping[str, int | None] | Set[str],
        overwrite: bool = False,
    ) -> Path:
        checked = destination(file_path, extensions, overwrite)
        checked.write_bytes(b"concurrent document")
        return checked

    monkeypatch.setattr(service, "destination", race_after_check)
    with pytest.raises(FileExistsError):
        service.save_document(
            models.SaveInput(component="writer", file_path=str(path))
        )
    assert path.read_bytes() == b"concurrent document"
    assert document.Saved is True
    assert session.target_name == original_target
    assert session.get_application().DisplayAlerts == 7
    document.SaveAs.assert_not_called()
    assert not list(tmp_path.glob(".*.recovery-*"))


def test_failed_new_save_removes_only_untouched_reservation(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "new.docx"
    document = session.get_document()

    def fail_save(file_path: str, file_format: int) -> None:
        assert Path(file_path).read_bytes() == b""
        raise RuntimeError("native failure before writing")

    document.SaveAs.side_effect = fail_save
    with pytest.raises(RuntimeError, match="native state may have changed"):
        service.save_document(
            models.SaveInput(component="writer", file_path=str(path))
        )
    assert not path.exists()
    assert not list(tmp_path.glob(".*.recovery-*"))
    document.SaveAs.assert_called_once()
    assert session.get_application().DisplayAlerts == 7


def test_failed_new_save_keeps_partial_output(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "new.docx"
    document = session.get_document()

    def fail_save(file_path: str, file_format: int) -> None:
        Path(file_path).write_bytes(b"partial document")
        raise RuntimeError("native failure after writing")

    document.SaveAs.side_effect = fail_save
    with pytest.raises(RuntimeError, match="native state may have changed"):
        service.save_document(
            models.SaveInput(component="writer", file_path=str(path))
        )
    assert path.read_bytes() == b"partial document"
    assert not list(tmp_path.glob(".*.recovery-*"))
    document.SaveAs.assert_called_once()


def test_failed_new_save_does_not_remove_replacement_empty_file(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "new.docx"
    replacement = tmp_path / "other.docx"
    replacement.touch()
    replacement_identity = replacement.stat().st_ino
    document = session.get_document()

    def fail_save(file_path: str, file_format: int) -> None:
        replacement.replace(file_path)
        raise RuntimeError("another process replaced the reservation")

    document.SaveAs.side_effect = fail_save
    with pytest.raises(RuntimeError, match="native state may have changed"):
        service.save_document(
            models.SaveInput(component="writer", file_path=str(path))
        )
    assert path.is_file()
    assert path.stat().st_ino == replacement_identity
    assert path.read_bytes() == b""


def test_same_path_save_does_not_require_exclusive_creation(
    session: SimpleNamespace,
) -> None:
    document = session.get_document()
    path = Path(document.FullName)
    path.write_bytes(b"original document")

    def save() -> None:
        with ZipFile(path, "w") as archive:
            archive.writestr("word/document.xml", "<document />")
        document.Saved = True

    document.Save.side_effect = save
    service.save_document(models.SaveInput(component="writer"))
    document.Save.assert_called_once_with()
    document.SaveAs.assert_not_called()
    assert document.Saved is True


def test_save_rejects_another_open_document(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "other.docx"
    other = SimpleNamespace(FullName=str(path))
    session.get_documents.return_value.append(other)
    with pytest.raises(ValueError, match="another open document"):
        service.save_document(
            models.SaveInput(
                component="writer", file_path=str(path), overwrite=True
            )
        )
    session.get_document().SaveAs.assert_not_called()


def test_save_requires_a_saved_path(session: SimpleNamespace) -> None:
    document = session.get_document()
    document.FullName = "Document1"
    document.Path = ""
    with pytest.raises(ValueError, match="supply file_path"):
        service.save_document(models.SaveInput(component="writer"))
    document.Save.assert_not_called()


def test_save_failure_restores_bytes_alerts_and_dirty_state(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "existing.docx"
    path.write_bytes(b"original")
    document = session.get_document()

    def fail_save(file_path: str, file_format: int) -> None:
        Path(file_path).write_bytes(b"partly written")
        document.FullName = file_path
        document.Saved = True
        raise RuntimeError("busy after mutation")

    document.SaveAs.side_effect = fail_save
    with pytest.raises(RuntimeError, match="native state may have changed"):
        service.save_document(
            models.SaveInput(
                component="writer", file_path=str(path), overwrite=True
            )
        )
    assert path.read_bytes() == b"original"
    assert document.Saved is False
    assert session.target_name == str(path)
    assert session.get_application().DisplayAlerts == 7
    assert document.SaveAs.call_count == 1
    assert not list(tmp_path.glob(".*.recovery-*"))


def test_invalid_saved_payload_restores_original(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "existing.docx"
    path.write_bytes(b"original")
    document = session.get_document()

    def wrong_payload(file_path: str, file_format: int) -> None:
        with ZipFile(file_path, "w") as archive:
            archive.writestr("xl/workbook.xml", "<workbook />")
        document.FullName = file_path
        document.Saved = True

    document.SaveAs.side_effect = wrong_payload
    with pytest.raises(
        RuntimeError, match="Existing destination bytes were preserved"
    ):
        service.save_document(
            models.SaveInput(
                component="writer", file_path=str(path), overwrite=True
            )
        )
    assert path.read_bytes() == b"original"
    assert document.SaveAs.call_count == 1


def test_failed_restore_retains_recovery_copy(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    path = tmp_path / "existing.docx"
    path.write_bytes(b"original")
    monkeypatch.setattr(
        files.os, "replace", Mock(side_effect=PermissionError("locked"))
    )
    with pytest.raises(RuntimeError, match="Original bytes are preserved at"):
        with files.protect_existing_file(path):
            path.write_bytes(b"damaged")
            raise RuntimeError("native failure")
    recovery = list(tmp_path.glob(".*.recovery-*"))
    assert len(recovery) == 1
    assert recovery[0].read_bytes() == b"original"


@pytest.mark.parametrize("failure", ["timeout", "disconnect"])
@pytest.mark.parametrize("destination", ["same", "overwrite", "new"])
def test_unknown_save_keeps_recovery_until_remote_write_finishes(
    monkeypatch: pytest.MonkeyPatch,
    session: SimpleNamespace,
    tmp_path: Path,
    failure: str,
    destination: str,
) -> None:
    document = session.get_document()
    path = (
        Path(document.FullName)
        if destination == "same"
        else tmp_path / "destination.docx"
    )
    existing = destination != "new"
    if existing:
        path.write_bytes(b"original")
    started, release, finished = Event(), Event(), Event()
    calls: list[str] = []

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:
            pass

        def do_POST(self) -> None:
            self.rfile.read(int(self.headers["Content-Length"]))
            calls.append(self.path)
            if self.path == "/session":
                value: Any = {"sessionId": "delayed-save"}
            else:
                if existing:
                    path.write_bytes(b"partial native write")
                started.set()
                if failure == "disconnect":
                    self.connection.shutdown(socket.SHUT_RDWR)
                    self.close_connection = True
                if not release.wait(5):
                    return
                path.write_bytes(b"completed native write")
                finished.set()
                value = json.dumps({"result": None})
            payload = json.dumps(
                {"status": 0, "isSuccess": True, "value": value}
            ).encode()
            try:
                self.send_response(200)
                self.send_header("Content-Length", str(len(payload)))
                self.end_headers()
                self.wfile.write(payload)
            except OSError:
                pass

    # Use local TCP so the real HTTP timeout path also runs on Windows CI.
    host = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    thread = Thread(target=host.serve_forever, daemon=True)
    thread.start()
    driver = macos.MacDriver(tmp_path)
    monkeypatch.setattr(driver, "_select", Mock(return_value=(tmp_path, 4242)))
    monkeypatch.setattr(
        macos,
        "UnixHttpConnection",
        lambda path, timeout: http.client.HTTPConnection(
            "127.0.0.1", host.server_port, timeout=timeout
        ),
    )

    def save(*args: object) -> None:
        driver.execute("writer", "app.ActiveDocument.Save();", timeout=0.2)

    document.Save.side_effect = save
    document.SaveAs.side_effect = save
    params = models.SaveInput(
        component="writer",
        file_path=None if destination == "same" else str(path),
        overwrite=destination == "overwrite",
    )
    worker = StaWorker("delayed save")
    try:
        with pytest.raises(
            UnknownOutcomeError, match="save outcome is unknown"
        ) as caught:
            worker.execute(service.save_document, params)
        assert started.is_set() and not finished.is_set()
        assert path.read_bytes() == (
            b"partial native write" if existing else b""
        )
        recovery = list(tmp_path.glob(".*.recovery-*"))
        assert len(recovery) == int(existing)
        if existing:
            assert recovery[0].read_bytes() == b"original"
            assert str(recovery[0]) in str(caught.value)
        else:
            assert "Original bytes" not in str(caught.value)
        assert "Existing destination bytes were preserved" not in str(
            caught.value
        )
        assert str(path) in str(caught.value)
        assert "Wait for WPS to finish" in str(caught.value)
        with pytest.raises(UnknownOutcomeError, match="unknown outcome"):
            driver.execute("writer", "app.ActiveDocument.Save();")
        assert len(calls) == 2
        assert document.Save.call_count + document.SaveAs.call_count == 1
        release.set()
        assert finished.wait(3)
        assert path.read_bytes() == b"completed native write"
        if existing:
            assert recovery[0].read_bytes() == b"original"
    finally:
        release.set()
        host.shutdown()
        host.server_close()
        thread.join(timeout=2)
        assert worker.close()


def test_save_success_updates_target(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "new.docx"
    document = session.get_document()

    def save(file_path: str, file_format: int) -> None:
        assert file_format == 12
        with ZipFile(file_path, "w") as archive:
            archive.writestr("word/document.xml", "<document />")
        document.FullName = file_path
        document.Name = Path(file_path).name
        document.Saved = True

    document.SaveAs.side_effect = save
    result = service.save_document(
        models.SaveInput(component="writer", file_path=str(path))
    )
    assert result == {
        "name": "new.docx",
        "full_name": str(path),
        "saved": True,
    }
    assert session.target_name == str(path)
    assert session.get_application().DisplayAlerts == 7


def test_close_unsaved_requires_explicit_choice(
    session: SimpleNamespace,
) -> None:
    with pytest.raises(ValueError, match="unsaved changes"):
        service.close_document(models.CloseInput(component="writer"))
    session.get_document().Close.assert_not_called()


def test_close_modes_are_mutually_exclusive() -> None:
    with pytest.raises(ValidationError, match="mutually exclusive"):
        models.CloseInput(
            component="wpp", save_changes=True, discard_changes=True
        )


def test_failed_wpp_close_restores_dirty_state(
    session: SimpleNamespace,
) -> None:
    session.component = "wpp"
    document = session.get_document()
    original_name = session.target_name
    document.Close.side_effect = RuntimeError("close failed")
    with pytest.raises(RuntimeError, match="close failed"):
        service.close_document(
            models.CloseInput(component="wpp", discard_changes=True)
        )
    assert document.Saved is False
    assert session.target_name == original_name
    document.Close.assert_called_once_with()


@pytest.mark.parametrize(
    ("verify", "exit_checks"),
    [
        (False, []),
        (True, [False, False]),
        (True, [True]),
        (True, [False, True]),
    ],
)
def test_disconnected_close_reports_unconfirmed_stage(
    monkeypatch: pytest.MonkeyPatch,
    session: SimpleNamespace,
    verify: bool,
    exit_checks: list[bool],
) -> None:
    document = session.get_document()
    exited = Mock(side_effect=exit_checks)
    session.close_presentation = windows.ComSession("wpp").close_presentation
    monkeypatch.setattr(
        windows, "_observe_last_window_exit", Mock(return_value=exited)
    )
    failed = session.get_documents if verify else document.Close
    failed.side_effect = NativeError("RPC failed", -2147023170)
    params = models.CloseInput(component="wpp", discard_changes=True)
    if any(exit_checks):
        assert service.close_document(params) == {"closed": document.FullName}
        assert session.target_name is None
    else:
        with pytest.raises(UnknownOutcomeError) as info:
            service.close_document(params)
        stage = "post-close verification" if verify else "Close()"
        assert stage in str(info.value)
        assert session.target_name == document.FullName
        assert document.Saved is False
    assert exited.call_count == len(exit_checks)
    assert session.get_documents.called == (verify and not exit_checks[0])
    document.Close.assert_called_once_with()


def test_successful_close_clears_target(session: SimpleNamespace) -> None:
    expected = session.target_name
    session.get_documents = lambda: []
    result = service.close_document(
        models.CloseInput(component="writer", discard_changes=True)
    )
    assert result == {"closed": expected}
    assert session.target_name is None
    session.get_document().Close.assert_called_once_with(False)


def test_silent_close_failure_restores_dirty_state(
    session: SimpleNamespace,
) -> None:
    document = session.get_document()
    session.get_documents = lambda: [document]
    with pytest.raises(RuntimeError, match="did not close"):
        service.close_document(
            models.CloseInput(component="wpp", discard_changes=True)
        )
    assert document.Saved is False
    assert session.target_name == document.FullName
    document.Close.assert_called_once_with()


def test_invalid_pdf_export_leaves_existing_file(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "existing.pdf"
    path.write_bytes(b"original")
    document = session.get_document()

    def export(file_path: str, file_format: int) -> None:
        Path(file_path).write_bytes(b"not a PDF")

    document.ExportAsFixedFormat.side_effect = export
    with pytest.raises(RuntimeError, match="PDF"):
        document_export.export_pdf(
            models.ExportInput(
                component="writer", file_path=str(path), overwrite=True
            )
        )
    assert path.read_bytes() == b"original"
    document.ExportAsFixedFormat.assert_called_once()


def test_pdf_export_refuses_file_created_during_native_export(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "race.pdf"
    document = session.get_document()

    def export(file_path: str, file_format: int) -> None:
        Path(file_path).write_bytes(b"%PDF-1.7\nexported document")
        path.write_bytes(b"concurrent document")

    document.ExportAsFixedFormat.side_effect = export
    with pytest.raises(FileExistsError):
        document_export.export_pdf(
            models.ExportInput(component="writer", file_path=str(path))
        )
    assert path.read_bytes() == b"concurrent document"
    assert not list(tmp_path.glob("wps-export-*"))
    document.ExportAsFixedFormat.assert_called_once()


def test_pdf_export_publishes_new_file(
    session: SimpleNamespace, tmp_path: Path
) -> None:
    path = tmp_path / "new.pdf"
    document = session.get_document()
    content = b"%PDF-1.7\nexported document"

    def export(file_path: str, file_format: int) -> None:
        Path(file_path).write_bytes(content)

    document.ExportAsFixedFormat.side_effect = export
    result = document_export.export_pdf(
        models.ExportInput(component="writer", file_path=str(path))
    )
    assert path.read_bytes() == content
    assert result == {"file_path": str(path), "bytes": len(content)}
    assert not list(tmp_path.glob("wps-export-*"))


@pytest.mark.parametrize(
    "path",
    [
        "relative.docx",
        "https://example.com/file.docx",
        "\\\\server\\file.docx",
    ],
)
def test_local_paths_reject_remote_and_relative(path: str) -> None:
    with pytest.raises(ValueError):
        paths.local_path(path)


@pytest.fixture
def presentation_session(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> SimpleNamespace:
    document = Mock()
    document.Name = "deck.pptx"
    document.FullName = str(tmp_path / document.Name)
    document.Path = str(tmp_path)
    document.Saved = False
    document.ReadOnly = 0
    document.Slides.Count = 3
    document.PageSetup.SlideWidth = 720.0
    document.PageSetup.SlideHeight = 540.0
    document.TemplateName = "Template"
    application = Mock()
    application.Presentations.Add.return_value = document
    application.Presentations.Open.return_value = document
    current = SimpleNamespace(
        component="wpp",
        spec=SPECS["wpp"],
        target_name=None,
        connect=Mock(return_value=application),
        get_document=Mock(return_value=document),
        get_documents=Mock(return_value=[]),
    )
    monkeypatch.setattr(service, "get_session", lambda component: current)
    monkeypatch.setattr(
        document_export, "get_session", lambda component: current
    )
    return current


def test_presentation_create_preserves_size_and_target_options(
    presentation_session: SimpleNamespace,
) -> None:
    result = service.create_document(
        models.CreateInput(component="wpp", preset="16:9")
    )
    document = presentation_session.get_document()
    assert (document.PageSetup.SlideWidth, document.PageSetup.SlideHeight) == (
        960.0,
        540.0,
    )
    assert result["template_name"] == "Template"
    assert result["slides_count"] == 3
    assert result["activated"] is True
    assert presentation_session.target_name == document.FullName
    document.Windows(1).Activate.assert_called_once()


@pytest.mark.parametrize("failure", ["renamed", "unreadable", "unknown"])
def test_failed_save_as_protects_positional_wpp_calls(
    presentation_session: SimpleNamespace,
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
    failure: str,
) -> None:
    session = Mock(wraps=presentation_session)
    presentation_session.get_application = presentation_session.connect
    monkeypatch.setattr(presentations, "get_session", lambda _: session)
    monkeypatch.setattr(slides, "get_session", lambda _: session)
    deck = session.get_document()
    original = deck.FullName
    name = PropertyMock(return_value=original)
    monkeypatch.setattr(type(deck), "FullName", name, raising=False)
    deck.Slides.Count = 1
    page = deck.Slides(1)
    page.SlideIndex, page.SlideID = 1, 101
    page.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = ""
    deck.Slides.Item.return_value = page
    orders = SlideOrders()
    listing = presentations.PresentationInput()

    def list_slides() -> None:
        orders.run(
            session,
            "wps_ppt_slides/list",
            listing,
            lambda: slides.list_slides(listing),
        )

    list_slides()
    destination = tmp_path / "renamed.pptx"
    params = models.SaveInput(
        component="wpp",
        file_path=str(tmp_path / "unused" / ".." / destination.name),
    )

    def fail_save(path: str, file_format: int) -> None:
        assert path == str(destination)
        if failure == "unknown":
            raise UnknownOutcomeError("SaveAs still running")
        name.return_value = path
        if failure == "unreadable":
            name.side_effect = RuntimeError("Document disconnected")
        raise RuntimeError("SaveAs failed after rename")

    deck.SaveAs.side_effect = fail_save
    with pytest.raises((UnknownOutcomeError, RuntimeError), match="save"):
        orders.run(
            session,
            "wps_documents/save",
            params,
            lambda: service.save_document(params),
        )
    deck.SaveAs.assert_called_once()
    name.side_effect = None
    edit = slides.SetSlideHiddenInput(slide_index=1, hidden=True)

    def hide_slide() -> None:
        orders.run(
            session,
            "wps_ppt_slides/set_hidden",
            edit,
            lambda: slides.set_slide_hidden(edit),
        )

    if failure == "renamed":
        hide_slide()
        page.SlideID = 102
    else:
        name.return_value = original
        with pytest.raises(WpsError, match="Refresh the list"):
            hide_slide()
    name.return_value = str(destination)
    with pytest.raises(WpsError, match="Refresh the list"):
        hide_slide()
    list_slides()
    hide_slide()
    assert page.SlideShowTransition.Hidden == -1


def test_template_copy_retains_dimensions_and_can_leave_target_unchanged(
    presentation_session: SimpleNamespace, tmp_path: Path
) -> None:
    template = tmp_path / "template.potx"
    template.write_bytes(b"template")
    result = service.create_document(
        models.CreateInput(
            component="wpp", template_path=str(template), activate=False
        )
    )
    application = presentation_session.connect.return_value
    application.Presentations.Open.assert_called_once_with(
        str(template), False, True, True
    )
    application.Presentations.Add.assert_not_called()
    assert result["slide_width"] == 720.0
    assert presentation_session.target_name is None
    presentation_session.get_document().Windows.assert_not_called()


@pytest.mark.parametrize(
    "options",
    [
        {"component": "writer", "preset": "16:9"},
        {"component": "wpp", "slide_width": 800.0},
        {"component": "wpp", "template_path": "template", "preset": "4:3"},
        {
            "component": "wpp",
            "preset": "4:3",
            "slide_width": 800.0,
            "slide_height": 600.0,
        },
    ],
)
def test_create_rejects_conflicting_presentation_options(
    options: dict[str, Any],
) -> None:
    with pytest.raises(ValidationError):
        models.CreateInput.model_validate(options)


def test_windowless_presentation_open_preserves_application_visibility(
    presentation_session: SimpleNamespace, tmp_path: Path
) -> None:
    source = tmp_path / "deck.pptx"
    source.write_bytes(b"document")
    result = service.open_document(
        models.OpenInput(
            component="wpp", file_path=str(source), with_window=False
        )
    )
    presentation_session.connect.assert_called_once_with(visible=None)
    presentation_session.connect.return_value.Presentations.Open.assert_called_once_with(
        str(source), ReadOnly=False, WithWindow=False
    )
    document = presentation_session.get_document()
    document.Windows.assert_not_called()
    assert result["activated"] is True
    assert presentation_session.target_name == document.FullName


def test_presentation_open_rejects_duplicate_before_native_open(
    presentation_session: SimpleNamespace, tmp_path: Path
) -> None:
    source = tmp_path / "deck.pptx"
    source.write_bytes(b"document")
    presentation_session.get_documents.return_value = [
        presentation_session.get_document()
    ]
    with pytest.raises(ValueError, match="already open"):
        service.open_document(
            models.OpenInput(component="wpp", file_path=str(source))
        )
    presentation_session.connect.return_value.Presentations.Open.assert_not_called()


def test_presentation_open_rejects_unsupported_files_before_connect(
    presentation_session: SimpleNamespace, tmp_path: Path
) -> None:
    source = tmp_path / "document.docx"
    source.write_bytes(b"document")
    with pytest.raises(ValueError, match="unsupported"):
        service.open_document(
            models.OpenInput(component="wpp", file_path=str(source))
        )
    presentation_session.connect.assert_not_called()


def test_presentation_activation_does_not_hide_unknown_outcome(
    presentation_session: SimpleNamespace,
) -> None:
    document = presentation_session.get_document()
    document.Windows(1).Activate.side_effect = UnknownOutcomeError(
        "reply lost"
    )
    with pytest.raises(UnknownOutcomeError, match="reply lost"):
        service.create_document(models.CreateInput(component="wpp"))


@pytest.mark.parametrize(
    "options",
    [
        {"component": "writer", "slide_range_start": 1, "slide_range_end": 2},
        {"component": "wpp", "slide_range_start": 1},
        {"component": "wpp", "slide_range_start": 3, "slide_range_end": 2},
    ],
)
def test_export_range_rejects_invalid_component_or_bounds(
    options: dict[str, Any],
) -> None:
    with pytest.raises(ValidationError):
        models.ExportInput.model_validate(
            {"file_path": "output.pdf", **options}
        )
