"""Regression tests for isError-compliance in Office-Word-MCP-Server.

52 `@mcp.tool()` handlers across `word_document_server/tools/` and
`utils/document_utils.py` caught `except Exception` and returned a
formatted `"Failed to ...: {str(e)}"` string. FastMCP wraps the
return value as success content with `isError=false`, so MCP clients
treat the failure as data and the LLM often proceeds as if the call
had succeeded.

The fix replaces each such return with bare `raise` so the original
exception propagates and FastMCP sets `isError=true` on the wire.

Reference: https://composio.dev/blog/mcp-security-vulnerabilities
(Dayna Blackwell MCP security audit, June 2026).
"""
import pytest

try:
    from fastmcp.exceptions import ToolError
except ImportError:  # fastmcp not on this platform
    ToolError = None  # type: ignore[misc,assignment]


pytestmark = pytest.mark.skipif(
    ToolError is None, reason="fastmcp not installed; skip when unavailable"
)


def test_add_heading_failure_raises_tool_error(monkeypatch, tmp_path):
    """A failing add_heading call must surface as ToolError (isError=true)."""
    from word_document_server.tools.content_tools import add_heading

    # Build a real docx but force save() to fail
    from docx import Document
    doc_path = tmp_path / "test.docx"
    Document().save(str(doc_path))

    def _raise(self, *args, **kwargs):
        raise PermissionError("write denied")

    monkeypatch.setattr("docx.document.Document.save", _raise)

    with pytest.raises(ToolError):
        # FastMCP is sync here — pass via asyncio if tool is async
        import asyncio
        coro = add_heading.fn if hasattr(add_heading, "fn") else add_heading
        try:
            result = coro(str(doc_path), "X", level=1)
        except TypeError:
            result = asyncio.run(add_heading(str(doc_path), "X", level=1))
        if asyncio.iscoroutine(result):
            asyncio.run(result)


def test_protection_failure_raises_tool_error(monkeypatch):
    """A failing protect_document call must surface as ToolError."""
    from word_document_server.tools.protection_tools import protect_document

    def _raise(*args, **kwargs):
        raise RuntimeError("encrypt failed")

    monkeypatch.setattr(
        "word_document_server.core.protection.apply_protection", _raise
    )

    with pytest.raises(ToolError):
        import asyncio
        coro = protect_document.fn if hasattr(protect_document, "fn") else protect_document
        try:
            coro("/tmp/nonexistent.docx", "password")
        except TypeError:
            asyncio.run(protect_document("/tmp/nonexistent.docx", "password"))
