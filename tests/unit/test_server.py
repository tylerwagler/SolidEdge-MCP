"""Smoke tests for the assembled server: registration, annotations, tags, prompts."""

from __future__ import annotations

import asyncio
import json
from unittest.mock import MagicMock

import pytest
from fastmcp import Client

from solidedge_mcp import server as server_module
from solidedge_mcp.server import create_server

EXPECTED_TAGS = {
    "app",
    "document",
    "sketch",
    "part",
    "assembly",
    "query",
    "export",
    "draft",
    "sheet_metal",
    "diagnostics",
}


@pytest.fixture(scope="module")
def mcp():
    return create_server()


def _run(coro):
    return asyncio.run(coro)


class TestRegistration:
    def test_module_level_server_exists(self):
        assert server_module.mcp.name == "Solid Edge MCP Server"

    def test_instructions_carry_the_core_contract(self, mcp):
        text = mcp.instructions or ""
        for needle in ("METERS", "DEGREES", "1=Top", "0-based", "close_sketch", "solidedge://"):
            assert needle in text

    def test_every_tool_has_annotations_and_tags(self, mcp):
        tools = _run(mcp.list_tools())
        assert len(tools) >= 100
        missing_annotations = [t.name for t in tools if t.annotations is None]
        missing_tags = [t.name for t in tools if not t.tags]
        assert missing_annotations == []
        assert missing_tags == []
        unknown_tags = {tag for t in tools for tag in (t.tags or set())} - EXPECTED_TAGS
        assert unknown_tags == set()

    def test_read_only_and_destructive_hints_are_populated(self, mcp):
        tools = _run(mcp.list_tools())
        read_only = [t.name for t in tools if t.annotations and t.annotations.read_only_hint]
        destructive = [t.name for t in tools if t.annotations and t.annotations.destructive_hint]
        assert len(read_only) >= 5, read_only
        assert len(destructive) >= 3, destructive
        assert not (set(read_only) & set(destructive))

    def test_tools_run_on_com_thread(self, mcp):
        tools = _run(mcp.list_tools())
        for tool in tools:
            fn = tool.fn
            assert getattr(fn, "__wrapped__", None) is not None, tool.name

    def test_resources_and_guides(self, mcp):
        resources = _run(mcp.list_resources())
        templates = _run(mcp.list_resource_templates())
        assert len(resources) + len(templates) == 55  # 53 data + 2 guides
        uris = {str(r.uri) for r in resources}
        assert "solidedge://guide/workflows" in uris
        assert "solidedge://guide/conventions" in uris
        for res in resources:
            uri = str(res.uri)
            if uri.startswith("solidedge://guide/"):
                assert res.mime_type == "text/markdown"
            else:
                assert res.mime_type == "application/json", uri

    def test_prompts_registered(self, mcp):
        prompts = _run(mcp.list_prompts())
        assert {
            "new_part",
            "design_review",
            "manufacturability_check",
            "troubleshoot_feature",
        } <= {p.name for p in prompts}


class TestEndToEnd:
    def test_guide_resource_readable(self, mcp):
        async def go():
            async with Client(mcp) as c:
                out = await c.read_resource("solidedge://guide/workflows")
                return out[0].text

        assert "create_sketch" in _run(go())

    def test_prompt_renders(self, mcp):
        async def go():
            async with Client(mcp) as c:
                out = await c.get_prompt("new_part", {"description": "a 10 mm cube"})
                return out.messages[0].content.text

        assert "a 10 mm cube" in _run(go())

    def test_tool_call_reaches_manager(self, mcp, monkeypatch):
        import solidedge_mcp.tools.connection as conn_tools

        fake = MagicMock()
        fake.get_info.return_value = {"version": "226"}
        fake.connect.return_value = {"status": "connected", "version": "226"}
        monkeypatch.setattr(conn_tools, "connection", fake)

        async def go():
            async with Client(mcp) as c:
                out = await c.call_tool("manage_connection", {"action": "connect"})
                return out.data if out.data is not None else json.loads(out.content[0].text)

        result = _run(go())
        assert result["status"] == "connected"
        fake.connect.assert_called_once()


class TestNoToolCanBreakTheContract:
    """Every tool returns {"error": ...}; none may raise out to the protocol.

    diagnose_api did: it reached COM itself without a try/except, so with no
    document open FastMCP answered with a protocol-level failure and a
    traceback rather than the shape callers handle.
    """

    def test_an_escaped_exception_becomes_an_error_dict(self):
        from solidedge_mcp.tools._registry import _never_raises

        def boom() -> dict:
            raise RuntimeError("no active document")

        result = _never_raises(boom)()

        assert result["error"].startswith("boom failed")
        assert "no active document" in result["error"]

    def test_a_normal_return_is_untouched(self):
        from solidedge_mcp.tools._registry import _never_raises

        def fine(a, b=2) -> dict:
            return {"status": "ok", "sum": a + b}

        assert _never_raises(fine)(1, b=3) == {"status": "ok", "sum": 4}

    def test_the_wrapper_keeps_the_signature_fastmcp_reads(self):
        import inspect

        from solidedge_mcp.tools._registry import _never_raises

        def sample(first: int, second: str = "x") -> dict:
            """Docstring that becomes the tool description."""
            return {}

        wrapped = _never_raises(sample)

        assert wrapped.__name__ == "sample"
        assert wrapped.__doc__ == sample.__doc__
        assert list(inspect.signature(wrapped).parameters) == ["first", "second"]

    def test_diagnose_api_answers_with_an_error_not_a_raise(self, monkeypatch):
        from solidedge_mcp.tools import diagnostics

        def boom():
            raise RuntimeError("No active document")

        monkeypatch.setattr(diagnostics.doc_manager, "get_active_document", boom)

        result = diagnostics.diagnose_api()

        assert "error" in result
        assert "No active document" in result["error"]
