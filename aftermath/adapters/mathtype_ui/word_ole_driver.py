from __future__ import annotations

import json
import shutil
import tempfile
from pathlib import Path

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
function Insert-MathTypeFromSource($doc, $equationIndex, $sourceText) {
  $record = [ordered]@{
    equation_index = $equationIndex
    status = 'failed'
    error = $null
    editor_closed = $false
  }
  try {
    $om = $doc.OMaths.Item([int]$equationIndex)
    $beforeInlineShapes = $doc.InlineShapes.Count
    $beforeOMaths = $doc.OMaths.Count
    $shape = $null
    $start = $om.Range.Start
    $insertRange = $doc.Range($start, $start)
    $insertRange.Select()
    $shape = $doc.Application.Selection.InlineShapes.AddOLEObject('Equation.DSMT4')
    $shape.OLEFormat.Activate()
    Start-Sleep -Seconds 3
    $p = Get-Process MathType -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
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
    for($i=0; $i -lt 20; $i++){
      Start-Sleep -Milliseconds 500
      $still = Get-Process MathType -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq $hwnd }
      if($null -eq $still){ $record.editor_closed = $true; break }
    }
    if(-not $record.editor_closed){ throw 'MathType editor did not close after paste/update.' }
    if($doc.InlineShapes.Count -le $beforeInlineShapes){ throw 'MathType OLE insertion did not increase InlineShapes.' }
    $doc.OMaths.Item([int]$equationIndex).Range.Delete()
    if($doc.InlineShapes.Count -le $beforeInlineShapes){
      try { $doc.Undo() | Out-Null } catch {}
      throw 'Inserted MathType OLE was lost while deleting original OMML.'
    }
    $record.status = 'converted'
  } catch {
    $record.error = $_.Exception.Message
    try {
      if($doc.OMaths.Count -lt $beforeOMaths){ $doc.Undo() | Out-Null }
    } catch {}
    try {
      if($shape -ne $null -and $doc.InlineShapes.Count -gt $beforeInlineShapes){ $shape.Range.Delete() }
    } catch {}
    try {
      if($doc.InlineShapes.Count -gt $beforeInlineShapes){
        for($i=$doc.InlineShapes.Count; $i -ge 1; $i--){
          $candidate = $doc.InlineShapes.Item($i)
          if($candidate.Range.Start -ge $start -and $candidate.Range.Start -le ($start + 5)){
            $candidate.Range.Delete()
            break
          }
        }
      }
    } catch {}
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
  $items = @($payload.equations | Sort-Object -Property equation_index -Descending)
  foreach($item in $items){
    $result.attempted_count += 1
    $source = if($item.latex){ [string]$item.latex } else { [string]$item.mathml }
    $record = Insert-MathTypeFromSource $doc $item.equation_index $source
    $result.records += @($record)
    if($record.status -eq 'converted'){ $result.converted_count += 1 } else { $result.failed_count += 1 }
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
