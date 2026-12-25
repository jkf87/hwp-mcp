from pathlib import Path
import sys

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from hwp_mcp_stdio_server import mcp


@pytest.mark.parametrize(
    ("tool", "required", "name"),
    [
        ("hwp_save", {}, "path"),
        ("hwp_set_font", {}, "name"),
        ("hwp_set_font", {}, "size"),
        ("hwp_create_document_from_text", {"content": "본문"}, "save_filename"),
    ],
)
def test_optional_arguments_accept_explicit_null(tool, required, name):
    # The schema advertises "default": null, so a client may send null explicitly.
    model = mcp._tool_manager.get_tool(tool).fn_metadata.arg_model
    args = model.model_validate({**required, name: None})
    assert getattr(args, name) is None
