# AGENTS.md — Guidance for Coding Agents (Codex, Antigravity, etc.)

## Repository Overview
`biovia-draw-mcp` is an unofficial Windows MCP server (Stdio JSON-RPC 2.0) bridging locally installed **BIOVIA Draw** (.NET 4.x x64 GAC assemblies + `SymyxDrawOLE.dll`) and **Microsoft Office** (Word `.docx` / PowerPoint `.pptx` native OLE objects).

## Key Commands
- **Build native C# engine (Windows):** `powershell -ExecutionPolicy Bypass -File .\build.ps1`
- **Run cross-platform unit tests (no BIOVIA Draw needed):** `python -m unittest discover -s tests -p "test_[^i]*.py" -v`
- **Run live Windows integration tests (requires BIOVIA Draw + Office):** `python tests/test_integration_live.py`

## Rules & Conventions
- **Zero proprietary binaries in git:** never commit `bin/`, `*.exe`, `*.dll`, or generated `.skc`/`.mol`/`.docx`/`.pptx`/`.pdf` files.
- **Zero external runtime pip dependencies:** keep `src/biovia_draw_mcp/` pure Python 3.9+ stdlib.
- **Strict MCP / OpenAI Codex JSON Schema compliance:** never use `oneOf`/`anyOf`/`allOf`/`$ref` in `TOOLS[*].inputSchema`; always provide explicit `type` and array `items`.
- **Clean stdio framing:** never print logs to `stdout` (always write logs to `stderr`) and keep LF-only (`\n`) stdout line endings on Windows.
