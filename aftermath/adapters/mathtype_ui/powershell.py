from __future__ import annotations

import json
import os
import subprocess
import tempfile
from pathlib import Path


def run_powershell_sta(script: str, env: dict[str, str] | None = None, timeout: int = 120) -> dict:
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8") as fh:
        fh.write(script)
        script_path = Path(fh.name)
    run_env = os.environ.copy()
    if env:
        run_env.update({key: str(value) for key, value in env.items()})
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Sta", "-ExecutionPolicy", "Bypass", "-File", str(script_path)],
            text=True,
            encoding="utf-8",
            errors="replace",
            capture_output=True,
            timeout=timeout,
            env=run_env,
        )
    except subprocess.TimeoutExpired as exc:
        return {
            "ok": False,
            "timeout": True,
            "error": f"PowerShell UI automation timed out after {timeout}s",
            "stdout": exc.stdout or "",
            "stderr": exc.stderr or "",
        }
    finally:
        try:
            script_path.unlink()
        except OSError:
            pass
    if result.returncode != 0:
        return {
            "ok": False,
            "timeout": False,
            "error": result.stderr.strip() or f"PowerShell exited {result.returncode}",
            "stdout": result.stdout,
            "stderr": result.stderr,
        }
    text = result.stdout.strip()
    if not text:
        return {"ok": False, "timeout": False, "error": "PowerShell returned no output", "stdout": result.stdout, "stderr": result.stderr}
    try:
        payload = json.loads(text)
    except json.JSONDecodeError as exc:
        return {
            "ok": False,
            "timeout": False,
            "error": f"PowerShell returned invalid JSON: {exc}",
            "stdout": result.stdout,
            "stderr": result.stderr,
        }
    if isinstance(payload, dict):
        payload.setdefault("ok", True)
        return payload
    return {"ok": True, "payload": payload}


def office_process_ids() -> set[int]:
    script = "Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id | ConvertTo-Json -Compress"
    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        text=True,
        encoding="utf-8",
        errors="replace",
        capture_output=True,
        timeout=15,
    )
    if result.returncode != 0 or not result.stdout.strip():
        return set()
    try:
        payload = json.loads(result.stdout)
    except json.JSONDecodeError:
        return set()
    if isinstance(payload, int):
        return {payload}
    if isinstance(payload, list):
        return {int(item) for item in payload}
    return set()


def cleanup_new_office_processes(before: set[int]) -> None:
    current = office_process_ids()
    new_ids = sorted(current - before)
    if not new_ids:
        return
    ids = ",".join(str(item) for item in new_ids)
    script = (
        f"$ids=@({ids}); "
        "foreach($id in $ids){ $p=Get-Process -Id $id -ErrorAction SilentlyContinue; if($p){ [void]$p.CloseMainWindow() } }; "
        "Start-Sleep -Seconds 2; "
        "foreach($id in $ids){ $p=Get-Process -Id $id -ErrorAction SilentlyContinue; if($p){ Stop-Process -Id $id -Force } }"
    )
    subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        text=True,
        encoding="utf-8",
        errors="replace",
        capture_output=True,
        timeout=20,
    )
