"""Use WPS menu commands for the macOS slide show lifecycle."""

import time

from wps_mcp.errors import WpsError
from wps_mcp.models import JsonObject, NativeObject

SLIDESHOW_SCRIPT = """
function controlSlideShow(app, presentation, input) {
    var operation = input.operation;
    var commandBars = app.CommandBars;
    var endShow = commandBars.FindControl(1, 708);
    if (!endShow) {
        throw new Error('WPS does not expose the End Show command');
    }

    function isSelected() {
        return app.ActivePresentation.FullName === presentation.FullName;
    }

    if (operation === 'start') {
        if (endShow.Enabled) {
            throw new Error('A slide show is already running');
        }
        if (!isSelected()) {
            if (!presentation.Windows.Count) {
                throw new Error('No editor window');
            }
            presentation.Windows.Item(1).Activate();
        }
        if (
            !isSelected() ||
            endShow.Enabled ||
            !commandBars.GetEnabledMso('SlideShowFromBeginning')
        ) {
            throw new Error('Cannot start the selected presentation');
        }
        commandBars.ExecuteMso('SlideShowFromBeginning');
        return true;
    }

    // WPS can retain an invalid SlideShowWindow after the show has ended.
    var running = Boolean(endShow.Enabled) && isSelected();
    if (operation === 'active') {
        return running;
    }
    if (!running) {
        if (operation === 'status') {
            return { running: false };
        }
        if (operation === 'stop') {
            return false;
        }
        throw new Error(
            'No slide show is running for the selected presentation'
        );
    }

    var showWindow = presentation.SlideShowWindow;
    if (
        !showWindow ||
        showWindow.Presentation.FullName !== presentation.FullName
    ) {
        throw new Error('Cannot identify the selected presentation show');
    }
    if (operation === 'stop') {
        endShow.Execute();
        return true;
    }
    if (operation === 'next' || operation === 'previous') {
        var commandId = operation === 'next' ? 92197 : 92198;
        var button = commandBars.FindControl(1, commandId);
        if (!button) {
            throw new Error(
                'WPS does not expose the ' + operation + ' command'
            );
        }
        if (button.Enabled) {
            button.Execute();
        }
        return true;
    }

    var view = showWindow.View;
    if (operation === 'goto') {
        var slide = requireSlide(presentation.Slides, input.slideId);
        view.GotoSlide(slide.SlideIndex);
        return true;
    }
    if (operation !== 'status') {
        throw new Error('Unknown slide show command: ' + operation);
    }
    var status = {
        running: true,
        current_slide: view.CurrentShowPosition,
        state: view.State,
        pointer_type: view.PointerType
    };
    if (input.slideId != null) {
        status.slide_id = view.Slide.SlideID;
    }
    return status;
}
"""


def menu_slideshow(
    presentation: NativeObject, operation: str, slide_id: int | None = None
) -> JsonObject:
    """Dispatch one guarded action and read its resulting playback state."""

    def send(command: str) -> NativeObject:
        return presentation._bridge.request(
            "slideshow",
            id=presentation._id,
            operation=command,
            slideId=slide_id,
        )

    if operation == "status":
        return send("status")
    command_sent = send(operation)
    if command_sent and operation in {"start", "stop"}:
        # Poll the menu state while WPS opens or closes the show window.
        expected_running = operation == "start"
        deadline = time.monotonic() + 3
        while send("active") != expected_running:
            if time.monotonic() >= deadline:
                raise WpsError(
                    f"Could not confirm slide show {operation}; "
                    "inspect WPS before retrying"
                )
            time.sleep(0.05)
    if operation == "stop":
        return {
            "success": True,
            "message": (
                "Slide show ended."
                if command_sent
                else "No slide show was running."
            ),
        }
    status: JsonObject = send("status")
    if operation == "goto" and status.get("slide_id") != slide_id:
        raise WpsError("Could not confirm the destination slide in the show")
    return status
