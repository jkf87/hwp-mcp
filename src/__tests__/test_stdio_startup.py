import os
from pathlib import Path
import shutil
import subprocess
import sys


def test_stdio_starts_when_log_cannot_be_opened(tmp_path):
    root = Path(__file__).resolve().parents[2]
    script = shutil.copy(root / "hwp_mcp_stdio_server.py", tmp_path)
    # A directory at the log path makes opening the file fail even for administrators.
    (tmp_path / "hwp_mcp_stdio_server.log").mkdir()
    result = subprocess.run(
        [sys.executable, script],
        cwd=tmp_path,
        env={**os.environ, "PYTHONPATH": str(root)},
        input=b"",
        capture_output=True,
        timeout=30,
    )
    assert result.returncode == 0, result.stderr.decode(errors="replace")
    assert b"Starting HWP MCP stdio server" in result.stderr
    assert result.stdout == b""
