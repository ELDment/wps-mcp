"""Own WPS application proxies on a single apartment thread."""

from __future__ import annotations

import gc
import sys
import time
from collections.abc import Callable, Iterator
from contextlib import AbstractContextManager, ExitStack, contextmanager
from importlib import import_module
from threading import current_thread
from typing import Any, ParamSpec, TypeVar

from wps_mcp.errors import (
    UnknownOutcomeError,
    WpsError,
    WpsUnavailableError,
    native_errors,
)
from wps_mcp.models import Component, NativeObject
from wps_mcp.native.capabilities import validate_visibility
from wps_mcp.native.components import BUSY_CODES
from wps_mcp.native.session import LocalSession
from wps_mcp.native.worker import StaWorker

P = ParamSpec("P")
T = TypeVar("T")

_WPP_MUTEX = r"Local\wps-mcp-wpp"


@contextmanager
def _wpp_call(cancelled: Callable[[], bool]) -> Iterator[bool]:
    """Share the WPP editor and clipboard across local MCP processes."""
    events = import_module("win32event")
    with ExitStack() as handles:
        mutex = events.CreateMutex(None, False, _WPP_MUTEX)
        handles.callback(mutex.Close)
        while not cancelled():
            status = events.WaitForSingleObject(mutex, 50)
            if status in (events.WAIT_OBJECT_0, events.WAIT_ABANDONED):
                handles.callback(events.ReleaseMutex, mutex)
                yield True
                return
            if status != events.WAIT_TIMEOUT:
                raise WpsError(f"Could not acquire WPP mutex: {status}")
        yield False


class ComSession(LocalSession):
    """Borrow one WPS application; own its proxies on one STA thread."""

    def __init__(
        self,
        component: Component,
        *,
        connector: Callable[[str, bool], NativeObject] | None = None,
        scope: Callable[[], AbstractContextManager[Any]] | None = None,
        queue_timeout: float = 60.0,
        call_timeout: float = 30.0,
    ) -> None:
        super().__init__(component)
        self._connector = connector
        self._scope = scope
        self.worker = StaWorker(
            self.spec.name,
            self._native_scope,
            call_scope=_wpp_call
            if component == "wpp" and sys.platform == "win32"
            else None,
            queue_timeout=queue_timeout,
            call_timeout=call_timeout,
        )

    @property
    def started(self) -> bool:
        """Report whether the COM apartment thread has started."""
        return self.worker.thread is not None

    @contextmanager
    def _native_scope(self) -> Iterator[None]:
        with ExitStack() as resources:
            if self._scope is not None:
                resources.enter_context(self._scope())
            else:
                if sys.platform != "win32":
                    raise WpsUnavailableError(
                        "Native WPS automation requires Windows"
                    )
                import pythoncom

                pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
                resources.callback(pythoncom.CoUninitialize)
            try:
                yield
            finally:
                self.application = None
                gc.collect()

    def _assert_thread(self) -> None:
        if current_thread() is not self.worker.thread:
            raise WpsError(
                "Native objects may only be accessed on their WPS worker"
            )

    def execute(
        self, function: Callable[P, T], *args: P.args, **kwargs: P.kwargs
    ) -> T:
        """Run once on the STA and detach the result before returning it."""

        def operation() -> T:
            deadline = time.monotonic() + 10.0
            while self.application is not None:
                try:
                    _ = self.application.Name
                    break
                except Exception as error:
                    if getattr(error, "hresult", None) not in BUSY_CODES:
                        self.application = None
                        break
                    if time.monotonic() >= deadline:
                        raise WpsError(
                            f"{self.spec.name} is busy; close its dialog"
                        ) from error
                    time.sleep(0.1)

            return self._run_native(function, *args, **kwargs)

        return self.worker.execute(operation)

    def connect(
        self, visible: bool | None = None, allow_launch: bool = True
    ) -> NativeObject:
        """Borrow or launch WPS on the STA, optionally setting visibility."""
        self._assert_thread()
        validate_visibility(self.component, visible)
        if self.application is None:
            if self._connector is not None:
                self.application = self._connector(
                    self.spec.prog_id, allow_launch
                )
            else:
                client = import_module("win32com.client")

                try:
                    self.application = client.GetActiveObject(
                        self.spec.prog_id
                    )
                except Exception as error:
                    if getattr(error, "hresult", None) in BUSY_CODES:
                        raise WpsUnavailableError(
                            f"{self.spec.name} is busy"
                        ) from error
                    if not allow_launch:
                        raise WpsUnavailableError(
                            f"{self.spec.name} is not running"
                        ) from error
                    try:
                        self.application = client.Dispatch(self.spec.prog_id)
                    except Exception as launch_error:
                        raise WpsUnavailableError(
                            f"Cannot start {self.spec.prog_id}"
                        ) from launch_error
        application = self.application
        if application is None:
            raise WpsUnavailableError(
                f"No application returned for {self.spec.prog_id}"
            )
        if visible is not None:
            application.Visible = visible
        return application

    def close_presentation(
        self, document: NativeObject, verify_closed: Callable[[], None]
    ) -> None:
        """Confirm a post-close disconnect only when the last WPP exited."""
        name = str(document.FullName)
        stage = "Close()"
        with ExitStack() as resources:
            exited = _observe_last_window_exit(document, resources)
            try:
                document.Close()
                stage = "post-close verification"
                if exited is not None and exited():
                    self.application = None
                    return
                verify_closed()
            except native_errors() as error:
                if getattr(error, "hresult", None) not in {
                    -2147023170,  # RPC_S_CALL_FAILED
                    -2147023174,  # RPC_S_SERVER_UNAVAILABLE
                    -2147417848,  # RPC_E_DISCONNECTED
                }:
                    raise
                if stage != "Close()" and exited is not None and exited():
                    self.application = None
                    return
                raise UnknownOutcomeError(
                    f"WPP disconnected during {stage} for {name}. "
                    f"Check open documents before retrying close: {error}"
                ) from error

    def close(self, timeout: float = 2.0) -> bool:
        """Release proxies after pending native operations finish."""
        return self.worker.close(timeout)

    def wait(self) -> None:
        """Wait for the apartment worker to release all native objects."""
        if self.worker.thread is not None:
            self.worker.thread.join()


def _observe_last_window_exit(
    document: NativeObject, resources: ExitStack
) -> Callable[[], bool] | None:
    """Pin the last presentation's window process before it can disappear."""
    if sys.platform != "win32":
        return None
    try:
        if document.Application.Presentations.Count != 1 or not (
            document.Windows.Count
        ):
            return None
        process = import_module("win32process")
        events = import_module("win32event")
        con = import_module("win32con")
        hwnd = _document_hwnd(document.Windows(1))
        if not hwnd:
            return None
        _, pid = process.GetWindowThreadProcessId(hwnd)
        handle = import_module("win32api").OpenProcess(
            con.SYNCHRONIZE | con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid
        )
        resources.callback(handle.Close)
    except Exception:
        return None

    def exited() -> bool:
        try:
            return (
                events.WaitForSingleObject(handle, 1000)
                == events.WAIT_OBJECT_0
                and process.GetExitCodeProcess(handle) == 0
            )
        except Exception:
            return False

    return exited


def _document_hwnd(window: NativeObject) -> int | None:
    """Match WPP's native object model when DocumentWindow.HWND is absent."""
    try:
        hwnd = window.HWND
        handle = hwnd() if callable(hwnd) else hwnd
        if isinstance(handle, int) and handle:
            return handle
    except native_errors() + (AttributeError, TypeError, ValueError):
        pass

    gui = import_module("win32gui")
    con = import_module("win32con")
    com = import_module("pythoncom")
    candidates: list[int] = []

    def collect(hwnd: int, _: None) -> None:
        if gui.GetClassName(hwnd) == "mdiClass":
            candidates.append(hwnd)

    gui.EnumWindows(
        lambda root, _: gui.EnumChildWindows(root, collect, None), None
    )
    for hwnd in candidates:
        try:
            # OBJID_NATIVEOM returns the document window's IDispatch.
            _, result = gui.SendMessageTimeout(
                hwnd, con.WM_GETOBJECT, 0, -16, con.SMTO_ABORTIFHUNG, 200
            )
            if (
                result
                and com.ObjectFromLresult(result, com.IID_IDispatch, 0)
                == window._oleobj_
            ):
                return hwnd
        except (com.com_error, gui.error):
            continue
    return None
