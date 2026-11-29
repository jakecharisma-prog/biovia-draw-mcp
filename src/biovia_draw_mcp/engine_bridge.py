"""Bridge to the native .NET 4.x x64 BioviaEngine.exe helper."""

import json
import os
import subprocess
import sys
import tempfile

# Repo root is two levels up from src/biovia_draw_mcp/
REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
ENGINE_EXE = os.path.join(REPO_ROOT, "bin", "BioviaEngine.exe")
BUILD_PS1 = os.path.join(REPO_ROOT, "build.ps1")


def log(msg: str) -> None:
    sys.stderr.write(f"[biovia-draw-mcp] {msg}\n")
    sys.stderr.flush()


def ensure_engine_built() -> str:
    """Return path to BioviaEngine.exe, auto-compiling via build.ps1 on first run if missing."""
    exe = os.environ.get("BIOVIA_ENGINE_EXE") or ENGINE_EXE
    if os.path.isfile(exe):
        return exe

    if sys.platform == "win32" and os.path.isfile(BUILD_PS1):
        log("BioviaEngine.exe not found — auto-building via build.ps1...")
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", BUILD_PS1],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if proc.returncode == 0 and os.path.isfile(exe):
            log("Auto-build succeeded.")
            return exe
        raise RuntimeError(
            f"Auto-build of BioviaEngine.exe failed (exit {proc.returncode}): "
            f"{(proc.stderr or proc.stdout or '').strip()}"
        )

    raise RuntimeError(
        f"BioviaEngine.exe not found at {exe}. On Windows, run '.\\build.ps1' to compile it "
        "against your locally installed BIOVIA Draw assemblies."
    )


def run_engine(command: str, payload: dict = None, timeout: int = 120) -> dict:
    """Execute a BioviaEngine.exe subcommand and return parsed JSON response."""
    exe = ensure_engine_built()
    req_file = None
    try:
        args = [exe, command]
        if payload is not None:
            fd, req_file = tempfile.mkstemp(prefix="biovia_req_", suffix=".json")
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False)
            args.append(req_file)

        proc = subprocess.run(
            args,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        stdout = (proc.stdout or "").strip()
        stderr = (proc.stderr or "").strip()

        parsed = None
        for line in reversed(stdout.splitlines()):
            line = line.strip()
            if line.startswith("{") and line.endswith("}"):
                try:
                    parsed = json.loads(line)
                    break
                except Exception:
                    pass

        if parsed is None:
            raise RuntimeError(
                f"BioviaEngine '{command}' returned non-JSON output (exit {proc.returncode}). "
                f"stdout={stdout[:400]!r} stderr={stderr[:400]!r}"
            )
        if not parsed.get("ok", False):
            raise RuntimeError(parsed.get("error") or f"BioviaEngine '{command}' failed: {parsed}")
        return parsed
    finally:
        if req_file and os.path.exists(req_file):
            try:
                os.remove(req_file)
            except Exception:
                pass
