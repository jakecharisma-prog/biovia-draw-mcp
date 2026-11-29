"""Cross-platform unit tests for the MCP JSON-RPC 2.0 protocol handler (mocked engine)."""

import json
import os
import sys
import unittest
from unittest.mock import patch

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))

from biovia_draw_mcp import server


class TestMcpProtocol(unittest.TestCase):
    def test_initialize_and_ping(self):
        resp = server.handle_rpc_message({
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {"protocolVersion": "2024-11-05"},
        })
        self.assertEqual(resp["result"]["serverInfo"]["name"], "biovia-draw")
        self.assertEqual(resp["result"]["serverInfo"]["version"], "2.0.0")
        self.assertIsNone(server.handle_rpc_message({"jsonrpc": "2.0", "method": "notifications/initialized"}))
        self.assertEqual(server.handle_rpc_message({"jsonrpc": "2.0", "id": 2, "method": "ping"})["result"], {})

    def test_tools_list_complete(self):
        resp = server.handle_rpc_message({"jsonrpc": "2.0", "id": 3, "method": "tools/list"})
        names = {t["name"] for t in resp["result"]["tools"]}
        expected = {
            "biovia_health",
            "biovia_list_presets",
            "biovia_create_structure",
            "biovia_create_reaction",
            "biovia_create_sequence",
            "biovia_open_structure",
            "biovia_copy_structure_to_clipboard",
            "biovia_read_structure",
            "biovia_read_clipboard",
            "biovia_convert_format",
            "biovia_validate_structure",
            "biovia_sdf_tools",
            "biovia_lookup_compound",
            "biovia_insert_ole_into_docx",
            "biovia_create_drug_report",
            "biovia_create_pptx_slides",
            "biovia_export_pdf",
        }
        self.assertEqual(names, expected)
        for name in names:
            self.assertIn(name, server.TOOL_HANDLERS)

    def test_unknown_tool_returns_rpc_error(self):
        resp = server.handle_rpc_message({
            "jsonrpc": "2.0",
            "id": 4,
            "method": "tools/call",
            "params": {"name": "nonexistent_tool", "arguments": {}},
        })
        self.assertIn("error", resp)
        self.assertEqual(resp["error"]["code"], -32601)

    @patch("biovia_draw_mcp.server.run_engine")
    def test_health_call_mocked(self, mock_engine):
        mock_engine.return_value = {"ok": True, "ole_progid_registered": True}
        resp = server.handle_rpc_message({
            "jsonrpc": "2.0",
            "id": 5,
            "method": "tools/call",
            "params": {"name": "biovia_health", "arguments": {}},
        })
        self.assertFalse(resp["result"]["isError"])
        payload = json.loads(resp["result"]["content"][0]["text"])
        self.assertTrue(payload["ok"])

    def test_wikipedia_blocked_before_engine_call(self):
        resp = server.handle_rpc_message({
            "jsonrpc": "2.0",
            "id": 6,
            "method": "tools/call",
            "params": {
                "name": "biovia_create_drug_report",
                "arguments": {
                    "output_docx_path": "out.docx",
                    "compounds": [{"name": "Aspirin", "smiles": "CC(=O)Oc1ccccc1C(=O)O", "source_url": "https://en.wikipedia.org/wiki/Aspirin"}],
                },
            },
        })
        self.assertTrue(resp["result"]["isError"])
        self.assertIn("Wikipedia", resp["result"]["content"][0]["text"])

    def test_codex_openai_strict_schema_and_discovery_methods(self):
        """Verify OpenAI Codex CLI / Responses API JSON Schema rules (no oneOf/anyOf/$ref, explicit types)."""
        forbidden = {"oneOf", "anyOf", "allOf", "$ref", "not"}

        def check_schema(node, path):
            self.assertIsInstance(node, dict, f"Schema node at {path} must be dict")
            for bad in forbidden:
                self.assertNotIn(bad, node, f"Forbidden keyword {bad!r} at {path} breaks OpenAI/Codex")
            self.assertIn("type", node, f"Missing 'type' at {path}")
            if node["type"] == "array":
                self.assertIn("items", node, f"Array missing 'items' at {path}")
                check_schema(node["items"], f"{path}.items")
            elif node["type"] == "object":
                for k, v in (node.get("properties") or {}).items():
                    check_schema(v, f"{path}.{k}")

        for tool in server.TOOLS:
            check_schema(tool["inputSchema"], tool["name"])

        # Discovery methods used by Codex / VS Code / MCP inspectors
        self.assertEqual(server.handle_rpc_message({"jsonrpc": "2.0", "id": 10, "method": "resources/list"})["result"], {"resources": []})
        self.assertEqual(server.handle_rpc_message({"jsonrpc": "2.0", "id": 11, "method": "resources/templates/list"})["result"], {"resourceTemplates": []})
        self.assertEqual(server.handle_rpc_message({"jsonrpc": "2.0", "id": 12, "method": "prompts/list"})["result"], {"prompts": []})
        self.assertEqual(server.handle_rpc_message({"jsonrpc": "2.0", "id": 13, "method": "logging/setLevel", "params": {"level": "info"}})["result"], {})

    def test_stdio_lf_only_framing(self):
        """Ensure server.py outputs pure LF-delimited JSON without CRLF corruption on Windows."""
        import subprocess
        repo_root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
        proc = subprocess.run(
            [sys.executable, "-u", os.path.join(repo_root, "server.py")],
            input=b'{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-03-26"}}\n',
            capture_output=True,
            timeout=10,
        )
        self.assertEqual(proc.returncode, 0)
        self.assertNotIn(b"\r\n", proc.stdout, "stdout must use pure LF framing for strict stdio MCP clients")
        resp = json.loads(proc.stdout.decode("utf-8").strip())
        self.assertEqual(resp["result"]["protocolVersion"], "2025-03-26")


if __name__ == "__main__":
    unittest.main()
