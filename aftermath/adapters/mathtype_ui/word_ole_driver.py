from __future__ import annotations

import json
import shutil
import tempfile
from pathlib import Path

from aftermath.errors import DocxPatchError

from .clipboard_payloads import build_clipboard_payloads
from .powershell import cleanup_new_office_processes, office_process_ids, run_powershell_sta
from .verification import verify_output


def clipboard_probe(
    latex: str | None = None,
    mathml: str | None = None,
    mathml_path: str | Path | None = None,
    out_path: str | Path | None = None,
    timeout: int = 120,
) -> dict:
    payloads = build_clipboard_payloads(latex=latex, mathml=mathml, mathml_path=mathml_path)
    report = {
        "mode": "clipboard_probe",
        "payload_count": len(payloads),
        "records": [],
        "successful_payloads": [],
        "status": "failed",
    }
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp)
        for payload in payloads:
            candidate_docx = base / f"{payload['name']}.docx"
            record = run_clipboard_payload(payload, candidate_docx, timeout=timeout)
            if candidate_docx.exists():
                verify = verify_output(candidate_docx)
                record["verification"] = verify
                record["status"] = classify_probe_record(record, verify)
            else:
                record.setdefault("status", record_status_from_error(record))
            report["records"].append(record)
            if record["status"] == "import_success":
                report["successful_payloads"].append(payload["name"])
                report["status"] = "success"
                break
    if not report["successful_payloads"] and report["records"]:
        statuses = {item.get("status") for item in report["records"]}
        report["status"] = "failed" if statuses else "not_run"
    if out_path:
        write_ui_report(report, out_path, "AfterMath MathType Clipboard Probe")
    return report


def generate_one_ui(
    out_path: str | Path,
    latex: str | None = None,
    mathml: str | None = None,
    mathml_path: str | Path | None = None,
    source_path: str | Path | None = None,
    report_path: str | Path | None = None,
    timeout: int = 120,
) -> dict:
    if source_path:
        source = json.loads(Path(source_path).read_text(encoding="utf-8"))
        latex = source.get("latex") or source.get("source_latex") or latex
        mathml = source.get("mathml") or mathml
    payloads = build_clipboard_payloads(latex=latex, mathml=mathml, mathml_path=mathml_path)
    out_path = Path(out_path)
    report = {
        "mode": "generate_one_ui",
        "output_path": None,
        "payload_count": len(payloads),
        "records": [],
        "selected_payload": None,
        "status": "failed",
        "notes": [],
    }
    if not payloads:
        report["notes"].append("No source payloads were provided.")
        write_ui_report(report, report_path, "AfterMath MathType Generate-One UI")
        return report

    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp)
        for payload in payloads:
            candidate_docx = base / f"{payload['name']}.docx"
            record = run_clipboard_payload(payload, candidate_docx, timeout=timeout)
            if candidate_docx.exists():
                verify = verify_output(candidate_docx)
                record["verification"] = verify
                record["status"] = classify_probe_record(record, verify)
            else:
                record.setdefault("status", record_status_from_error(record))
            report["records"].append(record)
            if record["status"] == "import_success":
                out_path.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(candidate_docx, out_path)
                final_verify = verify_output(out_path)
                report["output_path"] = str(out_path)
                report["selected_payload"] = payload["name"]
                report["verification"] = final_verify
                report["status"] = "success" if final_verify.get("status") == "valid" else "failed"
                break
    if report["status"] != "success":
        report["notes"].append("No clipboard payload produced a verified non-empty MathType OLE object.")
    write_ui_report(report, report_path, "AfterMath MathType Generate-One UI")
    return report


def replace_doc_omaths_ui(
    input_path: str | Path,
    output_path: str | Path,
    equations: list[dict],
    timeout: int = 300,
) -> dict:
    output_path = Path(output_path)
    payload = {
        "input_path": str(Path(input_path).resolve()),
        "output_path": str(output_path.resolve()),
        "equations": [
            {
                "equation_index": item.get("equation_index"),
                "target_omath_index": item.get("target_omath_index") or item.get("equation_index"),
                "paragraph_index": item.get("paragraph_index"),
                "latex": item.get("normalized_latex") or item.get("latex"),
                "mathml": item.get("mathml"),
            }
            for item in equations
        ],
    }
    before = office_process_ids()
    try:
        result = run_powershell_sta(
            REPLACE_DOC_SCRIPT,
            env={"AFTERMATH_UI_REPLACE": json.dumps(payload, ensure_ascii=False)},
            timeout=timeout,
        )
    finally:
        cleanup_new_office_processes(before)
    if output_path.exists():
        result["verification"] = verify_output(output_path)
    return result


def repair_output_ui(
    input_path: str | Path,
    output_path: str | Path,
    equations: list[int] | None = None,
    report_source: str | Path | None = None,
    report_path: str | Path | None = None,
    timeout: int = 300,
) -> dict:
    input_path = Path(input_path)
    output_path = Path(output_path)
    selected = resolve_repair_equations(input_path, equations=equations, report_source=report_source)
    before = verify_output(input_path)
    if not selected:
        report = {
            "mode": "repair_output",
            "input_path": str(input_path),
            "output_path": None,
            "requested_equations": equations or [],
            "selected_count": 0,
            "status": "failed",
            "error": "No repairable equations were found.",
            "before": before,
            "after": None,
            "records": [],
        }
        write_repair_report(report, report_path)
        return report
    replacement_timeout = max(timeout, len(selected) * 75 + 180)
    replacement = replace_doc_omaths_ui(input_path, output_path, selected, timeout=replacement_timeout)
    after = verify_output(output_path) if output_path.exists() else None
    converted = replacement.get("converted_count", 0)
    failed = replacement.get("failed_count", len(selected) - converted)
    verification_errors = repair_verification_errors(before, after, converted)
    if verification_errors:
        status = "failed_verification"
    elif converted == len(selected):
        status = "success"
    elif converted:
        status = "partial"
    else:
        status = "failed"
    report = {
        "mode": "repair_output",
        "input_path": str(input_path),
        "output_path": str(output_path) if output_path.exists() else None,
        "requested_equations": equations or [],
        "selected_count": len(selected),
        "selected_equations": selected,
        "replacement": replacement,
        "before": before,
        "after": after,
        "verification_errors": verification_errors,
        "summary": {
            "attempted": len(selected),
            "converted": converted,
            "preserved": failed,
            "failed": failed,
        },
        "records": normalize_records(replacement.get("records", [])),
        "status": status,
    }
    write_repair_report(report, report_path)
    return report


def repair_verification_errors(before: dict | None, after: dict | None, converted: int) -> list[str]:
    errors = []
    if not converted:
        return errors
    if not after:
        return ["Output verification did not run."]
    if after.get("status") != "valid":
        errors.append(f"Output verification status is {after.get('status')}.")
    before_omaths = before.get("omaths") if before else None
    after_omaths = after.get("omaths")
    if before_omaths is not None and after_omaths is not None:
        expected_max = max(int(before_omaths) - int(converted), 0)
        if int(after_omaths) > expected_max:
            errors.append(f"OMaths did not decrease as expected: before={before_omaths}, after={after_omaths}, converted={converted}.")
    before_nonempty = before.get("object_nonempty_count") if before else None
    after_nonempty = after.get("object_nonempty_count")
    if before_nonempty is not None and after_nonempty is not None:
        expected_min = int(before_nonempty) + int(converted)
        if int(after_nonempty) < expected_min:
            errors.append(
                f"Nonempty MathType object count did not increase as expected: "
                f"before={before_nonempty}, after={after_nonempty}, converted={converted}."
            )
    if after.get("suspicious_empty_ole_count"):
        errors.append(f"Suspicious empty OLE objects detected: {after.get('suspicious_empty_ole_count')}.")
    return errors


def resolve_repair_equations(
    input_path: str | Path,
    equations: list[int] | None = None,
    report_source: str | Path | None = None,
) -> list[dict]:
    from aftermath.reverse import reverse_docx_to_ir

    input_path = Path(input_path)
    source_report = find_repair_source_report(input_path, report_source)
    payload = json.loads(source_report.read_text(encoding="utf-8"))
    requested = set(equations or [])
    source_records = []
    for item in payload.get("per_equation", []):
        equation_index = int(item.get("equation_index") or 0)
        if requested and equation_index not in requested:
            continue
        if not requested and item.get("replacement_status") == "converted":
            continue
        source_records.append(item)
    source_records.sort(key=lambda item: (item.get("paragraph_index") or 0, item.get("equation_index") or 0))
    remaining = reverse_docx_to_ir(input_path, with_word_com=True).get("equations", [])
    remaining.sort(key=lambda item: (item.get("paragraph_index") or 0, item.get("range_start") or 0))
    used_remaining: set[int] = set()
    selected = []
    for position, item in enumerate(source_records):
        match = None
        paragraph_index = item.get("paragraph_index")
        for candidate in remaining:
            if candidate.get("equation_index") in used_remaining:
                continue
            if paragraph_index and candidate.get("paragraph_index") == paragraph_index:
                match = candidate
                break
        if match is None and position < len(remaining):
            for candidate in remaining:
                if candidate.get("equation_index") not in used_remaining:
                    match = candidate
                    break
        if match is None:
            continue
        used_remaining.add(match.get("equation_index"))
        selected.append({
            "equation_index": item.get("equation_index"),
            "target_omath_index": match.get("equation_index"),
            "paragraph_index": item.get("paragraph_index"),
            "target_paragraph_index": match.get("paragraph_index"),
            "latex": item.get("latex") or item.get("normalized_latex"),
            "mathml": item.get("mathml"),
            "omml_hash": item.get("omml_hash"),
            "target_omml_hash": match.get("original_hash"),
        })
    return selected


def find_repair_source_report(input_path: Path, report_source: str | Path | None = None) -> Path:
    candidates = []
    if report_source:
        candidates.append(Path(report_source))
    candidates.extend([
        input_path.with_suffix(".report.json"),
        input_path.with_suffix(".semantic-report.json"),
        input_path.with_name(f"{input_path.stem}.report.json"),
        input_path.with_name(f"{input_path.stem}.semantic-report.json"),
    ])
    for candidate in candidates:
        if candidate.exists():
            return candidate
    raise DocxPatchError(f"repair source report not found for {input_path}")


def write_repair_report(report: dict, out_path: str | Path | None) -> None:
    if not out_path:
        return
    path = Path(out_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md = path.with_suffix(".md")
    summary = report.get("summary", {})
    before = report.get("before") or {}
    after = report.get("after") or {}
    lines = [
        "# AfterMath Range-Safe Repair Report",
        "",
        f"- Input: `{report.get('input_path')}`",
        f"- Output: `{report.get('output_path')}`",
        f"- Status: {report.get('status')}",
        f"- Attempted: {summary.get('attempted', report.get('selected_count'))}",
        f"- Converted: {summary.get('converted')}",
        f"- Preserved: {summary.get('preserved')}",
        "",
        "## Before / After",
        "",
        f"- OMaths: {before.get('omaths')} / {after.get('omaths')}",
        f"- InlineShapes: {before.get('inline_shapes')} / {after.get('inline_shapes')}",
        f"- Paragraphs: {before.get('paragraphs')} / {after.get('paragraphs')}",
        f"- MathType-like: {before.get('mathtype_like_count')} / {after.get('mathtype_like_count')}",
        f"- Nonempty objects: {before.get('object_nonempty_count')} / {after.get('object_nonempty_count')}",
        f"- Suspicious empty OLE: {before.get('suspicious_empty_ole_count')} / {after.get('suspicious_empty_ole_count')}",
        "",
    ]
    if report.get("verification_errors"):
        lines.extend(["## Verification Errors", ""])
        for error in report["verification_errors"]:
            lines.append(f"- {error}")
        lines.append("")
    lines.extend(["## Records", ""])
    for item in report.get("records", []):
        lines.append(
            f"- #{item.get('equation_index')} target OMath {item.get('target_omath_index')}: "
            f"{item.get('status')} via {item.get('replacement_strategy')}"
        )
        if item.get("error"):
            lines.append(f"  Error: {item['error']}")
        for attempt in item.get("strategy_attempts", []):
            lines.append(f"  - {attempt.get('strategy')}: {attempt.get('status')}")
    md.write_text("\n".join(lines) + "\n", encoding="utf-8")


def normalize_records(records) -> list[dict]:
    if isinstance(records, dict):
        return [records]
    if isinstance(records, list):
        return [item for item in records if isinstance(item, dict)]
    return []


def run_clipboard_payload(payload: dict, output_docx: Path, timeout: int = 120) -> dict:
    before = office_process_ids()
    env = {
        "AFTERMATH_UI_PAYLOAD": json.dumps(payload, ensure_ascii=False),
        "AFTERMATH_UI_OUTPUT": str(output_docx),
    }
    try:
        result = run_powershell_sta(CLIPBOARD_IMPORT_SCRIPT, env=env, timeout=timeout)
        return {
            "payload_name": payload.get("name"),
            "payload_kind": payload.get("kind"),
            "payload_description": payload.get("description"),
            "output_path": str(output_docx) if output_docx.exists() else None,
            "automation": result,
        }
    finally:
        cleanup_new_office_processes(before)


def classify_probe_record(record: dict, verification: dict) -> str:
    automation = record.get("automation", {})
    if automation.get("timeout"):
        return "timeout"
    if not automation.get("mathtype_window_found", False):
        return "editor_not_found"
    if not automation.get("saved", False):
        return "save_failed"
    if verification.get("status") == "valid":
        return "import_success"
    if verification.get("status") == "suspicious_empty_ole":
        return "empty_object"
    return "parse_failed"


def record_status_from_error(record: dict) -> str:
    automation = record.get("automation", {})
    if automation.get("timeout"):
        return "timeout"
    if not automation.get("mathtype_window_found", False):
        return "editor_not_found"
    if automation.get("error"):
        return "save_failed"
    return "parse_failed"


def write_ui_report(report: dict, out_path: str | Path | None, title: str) -> None:
    if not out_path:
        return
    path = Path(out_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md = path.with_suffix(".md")
    lines = [
        f"# {title}",
        "",
        f"- Status: {report.get('status')}",
        f"- Payloads: {report.get('payload_count')}",
    ]
    if report.get("selected_payload"):
        lines.append(f"- Selected payload: {report['selected_payload']}")
    if report.get("output_path"):
        lines.append(f"- Output: `{report['output_path']}`")
    lines.extend(["", "## Records", ""])
    for item in report.get("records", []):
        lines.append(f"- {item.get('payload_name')}: {item.get('status')}")
        error = item.get("automation", {}).get("error")
        if error:
            lines.append(f"  Error: {error}")
    for note in report.get("notes", []):
        lines.append(f"- Note: {note}")
    md.write_text("\n".join(lines) + "\n", encoding="utf-8")


CLIPBOARD_IMPORT_SCRIPT = r'''
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8
$ErrorActionPreference = "Continue"
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class AMWin32Cmd {
[DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
[DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
}
"@
$payload = $env:AFTERMATH_UI_PAYLOAD | ConvertFrom-Json
$out = $env:AFTERMATH_UI_OUTPUT
$before = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$result = [ordered]@{
  ok = $false
  payload_name = $payload.name
  mathtype_window_found = $false
  paste_sent = $false
  update_sent = $false
  close_sent = $false
  editor_closed = $false
  saved = $false
  word_inline_shapes = $null
  word_omaths = $null
  error = $null
  steps = @()
}
$word = $null
$doc = $null
function Set-AfterMathClipboard($payload) {
  $data = New-Object System.Windows.Forms.DataObject
  if($payload.kind -eq 'html'){
    $data.SetData('HTML Format', $payload.html)
    $data.SetText($payload.text)
  } elseif($payload.kind -eq 'rtf'){
    $data.SetData([System.Windows.Forms.DataFormats]::Rtf, $payload.rtf)
    $data.SetText($payload.text)
  } else {
    $data.SetText($payload.text)
  }
  [System.Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
try {
  if(Test-Path -LiteralPath $out){ Remove-Item -LiteralPath $out -Force }
  $word = New-Object -ComObject Word.Application
  $word.Visible = $true
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Add()
  $shape = $doc.InlineShapes.AddOLEObject('Equation.DSMT4')
  $result.steps += 'inserted_ole'
  $shape.OLEFormat.Activate()
  $result.steps += 'activated_editor'
  Start-Sleep -Seconds 3
  $p = Get-Process MathType -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
  if($null -eq $p){ throw 'MathType editor window not found' }
  $result.mathtype_window_found = $true
  $hwnd = [intptr]$p.MainWindowHandle
  [void][AMWin32Cmd]::SetForegroundWindow($hwnd)
  Set-AfterMathClipboard $payload
  Start-Sleep -Milliseconds 300
  [void][AMWin32Cmd]::PostMessage($hwnd, 0x111, [intptr]505, [intptr]::Zero)
  $result.paste_sent = $true
  Start-Sleep -Seconds 2
  [void][AMWin32Cmd]::PostMessage($hwnd, 0x111, [intptr]403, [intptr]::Zero)
  $result.update_sent = $true
  Start-Sleep -Seconds 2
  [void][AMWin32Cmd]::PostMessage($hwnd, 0x111, [intptr]402, [intptr]::Zero)
  $result.close_sent = $true
  for($i=0; $i -lt 20; $i++){
    Start-Sleep -Milliseconds 500
    $still = Get-Process MathType -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq $hwnd }
    if($null -eq $still){ $result.editor_closed = $true; break }
  }
  if(-not $result.editor_closed){
    $result.error = 'MathType editor did not close after update/close commands.'
  } else {
    $doc.SaveAs2($out)
    $result.saved = $true
    $result.word_inline_shapes = $doc.InlineShapes.Count
    $result.word_omaths = $doc.OMaths.Count
    $result.ok = $true
  }
} catch {
  $result.error = $_.Exception.Message
} finally {
  if($result.editor_closed -and $doc -ne $null){ try { $doc.Close($false) | Out-Null } catch {} }
  if($result.editor_closed -and $word -ne $null){ try { $word.Quit() | Out-Null } catch {} }
  $after = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
  foreach($p in $after){ try { [void]$p.CloseMainWindow() } catch {} }
  Start-Sleep -Seconds 2
  $after = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
  foreach($p in $after){ try { Stop-Process -Id $p.Id -Force } catch {} }
}
$result | ConvertTo-Json -Depth 8 -Compress
'''


REPLACE_DOC_SCRIPT = r'''
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8
$ErrorActionPreference = "Continue"
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class AMReplaceCmd {
[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
[DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
}
"@
$payload = $env:AFTERMATH_UI_REPLACE | ConvertFrom-Json
$before = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$result = [ordered]@{
  ok = $false
  input_path = $payload.input_path
  output_path = $payload.output_path
  attempted_count = 0
  converted_count = 0
  failed_count = 0
  records = @()
  error = $null
}
$word = $null
$doc = $null
function Set-PlainClipboard($text) {
  $data = New-Object System.Windows.Forms.DataObject
  $data.SetText($text)
  [System.Windows.Forms.Clipboard]::SetDataObject($data, $true)
}
function Add-Attempt($record, $strategy, $status, $error) {
  $attempt = [ordered]@{
    strategy = $strategy
    status = $status
    error = $error
  }
  [void]($record.strategy_attempts = @($record.strategy_attempts) + @($attempt))
  return
}
function Start-UndoRecord($doc, $name) {
  try {
    $doc.Application.UndoRecord.StartCustomRecord($name)
    return $true
  } catch {
    return $false
  }
}
function End-UndoRecord($doc, $started) {
  if($started){ try { $doc.Application.UndoRecord.EndCustomRecord() } catch {} }
}
function Rollback-UndoRecord($doc, $started) {
  End-UndoRecord $doc $started
  try { $doc.Undo() | Out-Null } catch {}
}
function Invoke-MathTypeSourceImport($shape, $sourceText, $record) {
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 3
  $p = Get-Process MathType -ErrorAction SilentlyContinue |
    Where-Object { $_.MainWindowHandle -ne 0 } |
    Sort-Object -Property StartTime -Descending |
    Select-Object -First 1
  if($null -eq $p){ throw 'MathType editor window not found' }
  $hwnd = [intptr]$p.MainWindowHandle
  [void][AMReplaceCmd]::SetForegroundWindow($hwnd)
  Set-PlainClipboard $sourceText
  Start-Sleep -Milliseconds 300
  [void][AMReplaceCmd]::PostMessage($hwnd, 0x111, [intptr]505, [intptr]::Zero)
  Start-Sleep -Seconds 2
  [void][AMReplaceCmd]::PostMessage($hwnd, 0x111, [intptr]403, [intptr]::Zero)
  Start-Sleep -Seconds 2
  [void][AMReplaceCmd]::PostMessage($hwnd, 0x111, [intptr]402, [intptr]::Zero)
  $closed = $false
  for($i=0; $i -lt 20; $i++){
    Start-Sleep -Milliseconds 500
    $still = Get-Process MathType -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq $hwnd }
    if($null -eq $still){ $closed = $true; break }
  }
  $record.editor_closed = $closed
  if(-not $closed){ throw 'MathType editor did not close after paste/update.' }
}
function Find-AnchorRange($doc, $anchor) {
  $range = $doc.Content.Duplicate
  $range.Find.ClearFormatting()
  $range.Find.Text = $anchor
  $found = $range.Find.Execute()
  if(-not $found){ throw "Anchor not found: $anchor" }
  return $range
}
function Try-DefaultInsertThenDelete($doc, $targetIndex, $sourceText, $record) {
  $strategy = 'v0.4.2_default'
  $undo = Start-UndoRecord $doc $strategy
  try {
    $om = $doc.OMaths.Item([int]$targetIndex)
    $beforeInlineShapes = $doc.InlineShapes.Count
    $beforeOMaths = $doc.OMaths.Count
    $start = $om.Range.Start
    $insertRange = $doc.Range($start, $start)
    $insertRange.Select()
    $shape = $doc.Application.Selection.InlineShapes.AddOLEObject('Equation.DSMT4')
    Invoke-MathTypeSourceImport $shape $sourceText $record
    if($doc.InlineShapes.Count -le $beforeInlineShapes){ throw 'MathType OLE insertion did not increase InlineShapes.' }
    $doc.OMaths.Item([int]$targetIndex).Range.Delete()
    if($doc.InlineShapes.Count -le $beforeInlineShapes){ throw 'delete_would_swallow_inserted_object' }
    if($doc.OMaths.Count -ge $beforeOMaths){ throw 'Original OMML was not removed.' }
    End-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'success' $null
    $record.replacement_strategy = $strategy
    $record.object_nonempty = $true
    return $true
  } catch {
    $err = $_.Exception.Message
    Rollback-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'failed' $err
    $record.error = $err
    return $false
  }
}
function Try-DeleteFirstAnchorInsert($doc, $targetIndex, $sourceText, $record) {
  $strategy = 'delete_first_anchor_insert'
  $undo = Start-UndoRecord $doc $strategy
  try {
    $om = $doc.OMaths.Item([int]$targetIndex)
    $beforeInlineShapes = $doc.InlineShapes.Count
    $beforeOMaths = $doc.OMaths.Count
    $beforeParagraphs = $doc.Paragraphs.Count
    $start = $om.Range.Start
    $end = $om.Range.End
    $anchor = '[[AFTERMATH_ANCHOR_' + ([guid]::NewGuid().ToString('N')) + ']]'
    $doc.Range($start, $start).Text = $anchor
    $deleteRange = $doc.Range($start + $anchor.Length, $end + $anchor.Length)
    $deleteRange.Delete()
    if($doc.OMaths.Count -ge $beforeOMaths){ throw 'Anchor strategy did not remove the original OMML.' }
    $anchorRange = Find-AnchorRange $doc $anchor
    $insertStart = $anchorRange.Start
    $anchorRange.Delete()
    $insertRange = $doc.Range($insertStart, $insertStart)
    $insertRange.Select()
    $shape = $doc.Application.Selection.InlineShapes.AddOLEObject('Equation.DSMT4')
    Invoke-MathTypeSourceImport $shape $sourceText $record
    if($doc.InlineShapes.Count -le $beforeInlineShapes){ throw 'Anchor strategy did not add a MathType InlineShape.' }
    if($doc.Paragraphs.Count -lt ($beforeParagraphs - 1)){ throw 'Paragraph count dropped unexpectedly.' }
    End-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'success' $null
    $record.replacement_strategy = $strategy
    $record.object_nonempty = $true
    return $true
  } catch {
    $err = $_.Exception.Message
    Rollback-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'failed' $err
    $record.error = $err
    return $false
  }
}
function Try-TempDocCopyPaste($doc, $targetIndex, $sourceText, $record) {
  $strategy = 'temp_doc_copy_paste'
  $undo = Start-UndoRecord $doc $strategy
  $tempDoc = $null
  try {
    $beforeInlineShapes = $doc.InlineShapes.Count
    $beforeOMaths = $doc.OMaths.Count
    $tempDoc = $doc.Application.Documents.Add()
    $tempShape = $tempDoc.InlineShapes.AddOLEObject('Equation.DSMT4')
    Invoke-MathTypeSourceImport $tempShape $sourceText $record
    if($tempDoc.InlineShapes.Count -lt 1){ throw 'Temporary MathType object was not created.' }
    $tempDoc.InlineShapes.Item(1).Range.Copy()
    $om = $doc.OMaths.Item([int]$targetIndex)
    $om.Range.Select()
    $doc.Application.Selection.Paste()
    if($doc.InlineShapes.Count -le $beforeInlineShapes){ throw 'Paste did not add a MathType InlineShape.' }
    if($doc.OMaths.Count -ge $beforeOMaths){ throw 'Paste did not replace the original OMML.' }
    End-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'success' $null
    $record.replacement_strategy = $strategy
    $record.object_nonempty = $true
    return $true
  } catch {
    $err = $_.Exception.Message
    Rollback-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'failed' $err
    $record.error = $err
    return $false
  } finally {
    if($tempDoc -ne $null){ try { $tempDoc.Close($false) | Out-Null } catch {} }
  }
}
function Try-ParagraphLocalRebuild($doc, $targetIndex, $sourceText, $record) {
  $strategy = 'paragraph_local_rebuild'
  $undo = Start-UndoRecord $doc $strategy
  try {
    $om = $doc.OMaths.Item([int]$targetIndex)
    $beforeInlineShapes = $doc.InlineShapes.Count
    $beforeOMaths = $doc.OMaths.Count
    $beforeParagraphs = $doc.Paragraphs.Count
    $paragraph = $om.Range.Paragraphs.Item(1)
    $paraStart = $paragraph.Range.Start
    $paraEnd = $paragraph.Range.End
    $style = $paragraph.Range.Style
    $alignment = $paragraph.Alignment
    $leftIndent = $paragraph.LeftIndent
    $rightIndent = $paragraph.RightIndent
    $firstLineIndent = $paragraph.FirstLineIndent
    $beforeText = $doc.Range($paraStart, $om.Range.Start).Text
    $afterEnd = $paraEnd - 1
    if($afterEnd -lt $om.Range.End){ $afterEnd = $om.Range.End }
    $afterText = $doc.Range($om.Range.End, $afterEnd).Text
    $anchor = '[[AFTERMATH_ANCHOR_' + ([guid]::NewGuid().ToString('N')) + ']]'
    $replaceRange = $doc.Range($paraStart, $paraEnd - 1)
    $replaceRange.Text = $beforeText + $anchor + $afterText
    $newParagraph = $doc.Range($paraStart, $paraStart).Paragraphs.Item(1)
    try { $newParagraph.Range.Style = $style } catch {}
    try { $newParagraph.Alignment = $alignment } catch {}
    try { $newParagraph.LeftIndent = $leftIndent } catch {}
    try { $newParagraph.RightIndent = $rightIndent } catch {}
    try { $newParagraph.FirstLineIndent = $firstLineIndent } catch {}
    if($doc.OMaths.Count -ge $beforeOMaths){ throw 'Paragraph rebuild did not remove the original OMML.' }
    $anchorRange = Find-AnchorRange $doc $anchor
    $insertStart = $anchorRange.Start
    $anchorRange.Delete()
    $insertRange = $doc.Range($insertStart, $insertStart)
    $insertRange.Select()
    $shape = $doc.Application.Selection.InlineShapes.AddOLEObject('Equation.DSMT4')
    Invoke-MathTypeSourceImport $shape $sourceText $record
    if($doc.InlineShapes.Count -le $beforeInlineShapes){ throw 'Paragraph rebuild did not add a MathType InlineShape.' }
    if($doc.Paragraphs.Count -lt ($beforeParagraphs - 1)){ throw 'Paragraph count dropped unexpectedly.' }
    End-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'success' $null
    $record.replacement_strategy = $strategy
    $record.object_nonempty = $true
    return $true
  } catch {
    $err = $_.Exception.Message
    Rollback-UndoRecord $doc $undo
    Add-Attempt $record $strategy 'failed' $err
    $record.error = $err
    return $false
  }
}
function Insert-MathTypeFromSource($doc, $item) {
  $equationIndex = [int]$item.equation_index
  $targetIndex = if($item.target_omath_index){ [int]$item.target_omath_index } else { $equationIndex }
  # Prefer MathML for replacement. MathType accepts plain MathML more reliably
  # for reconstructed OMML with cases/matrices/text tokens; LaTeX import can
  # render unparsed source fragments as red MathType error text.
  $sourceText = if($item.mathml){ [string]$item.mathml } else { [string]$item.latex }
  $record = [ordered]@{
    equation_index = $equationIndex
    target_omath_index = $targetIndex
    paragraph_index = $item.paragraph_index
    status = 'preserved'
    error = $null
    editor_closed = $false
    object_nonempty = $false
    replacement_strategy = 'preserved'
    strategy_attempts = @()
  }
  try {
    if($targetIndex -lt 1 -or $targetIndex -gt $doc.OMaths.Count){ throw "Target OMath index out of range: $targetIndex" }
    $ok = ((Try-DefaultInsertThenDelete $doc $targetIndex $sourceText $record) | Select-Object -Last 1)
    if($ok -ne $true){ $ok = ((Try-DeleteFirstAnchorInsert $doc $targetIndex $sourceText $record) | Select-Object -Last 1) }
    if($ok -ne $true){ $ok = ((Try-TempDocCopyPaste $doc $targetIndex $sourceText $record) | Select-Object -Last 1) }
    if($ok -ne $true){ $ok = ((Try-ParagraphLocalRebuild $doc $targetIndex $sourceText $record) | Select-Object -Last 1) }
    if($ok){
      $record.status = 'converted'
      $record.error = $null
    }
  } catch {
    $record.error = $_.Exception.Message
    Add-Attempt $record 'preflight' 'failed' $record.error
  }
  return $record
}
try {
  if(Test-Path -LiteralPath $payload.output_path){ Remove-Item -LiteralPath $payload.output_path -Force }
  Copy-Item -LiteralPath $payload.input_path -Destination $payload.output_path -Force
  $word = New-Object -ComObject Word.Application
  $word.Visible = $true
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($payload.output_path, $false, $false)
  $items = @($payload.equations | Sort-Object -Property target_omath_index -Descending)
  foreach($item in $items){
    $result.attempted_count += 1
    $record = Insert-MathTypeFromSource $doc $item
    $result.records += @($record)
    if($record.status -eq 'converted'){ $result.converted_count += 1 } else { $result.failed_count += 1 }
    if($record.status -eq 'converted'){ try { $doc.Save() | Out-Null } catch {} }
  }
  $doc.Save()
  $result.ok = $true
} catch {
  $result.error = $_.Exception.Message
} finally {
  if($doc -ne $null){ try { $doc.Close($true) | Out-Null } catch {} }
  if($word -ne $null){ try { $word.Quit() | Out-Null } catch {} }
  $after = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
  foreach($p in $after){ try { [void]$p.CloseMainWindow() } catch {} }
  Start-Sleep -Seconds 2
  $after = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
  foreach($p in $after){ try { Stop-Process -Id $p.Id -Force } catch {} }
}
$result | ConvertTo-Json -Depth 8 -Compress
'''
