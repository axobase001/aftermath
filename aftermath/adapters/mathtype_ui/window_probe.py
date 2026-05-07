from __future__ import annotations

import json
from pathlib import Path

from .powershell import cleanup_new_office_processes, office_process_ids, run_powershell_sta


KEYWORDS_IMPORT = ("Paste", "Insert", "Import", "TeX", "LaTeX", "MathML", "Convert", "Translators", "Equation")
KEYWORDS_IMPORT_CN = ("粘贴", "插入", "导入", "转换", "翻译", "公式", "预置")
KEYWORDS_SAVE = ("Close", "Return", "Update", "Save", "关闭", "返回", "更新", "保存")


def ui_probe(out_path: str | Path | None = None, timeout: int = 120) -> dict:
    before = office_process_ids()
    try:
        report = run_powershell_sta(UI_PROBE_SCRIPT, timeout=timeout)
    finally:
        cleanup_new_office_processes(before)
    report.setdefault("mathtype_window_found", False)
    report.setdefault("window_titles", [])
    report.setdefault("controls", [])
    report.setdefault("menus", [])
    report["candidate_import_actions"] = candidates(report, KEYWORDS_IMPORT + KEYWORDS_IMPORT_CN)
    report["candidate_clipboard_actions"] = candidates(report, ("Paste", "粘贴", "Copy", "复制", "Cut", "剪切"))
    report["candidate_save_close_actions"] = candidates(report, KEYWORDS_SAVE)
    if out_path:
        path = Path(out_path)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def candidates(report: dict, keywords: tuple[str, ...]) -> list[dict]:
    found = []
    for item in report.get("menus", []):
        text = item.get("path", "")
        if any(keyword.lower() in text.lower() for keyword in keywords):
            found.append(item)
    for item in report.get("controls", []):
        text = " ".join(str(item.get(key, "")) for key in ("name", "class", "type", "automation_id"))
        if any(keyword.lower() in text.lower() for keyword in keywords):
            found.append(item)
    return found


UI_PROBE_SCRIPT = r'''
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8
$ErrorActionPreference = "Continue"
Add-Type -AssemblyName UIAutomationClient
Add-Type @"
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class AMWin32Menu {
[DllImport("user32.dll")] public static extern IntPtr GetMenu(IntPtr hWnd);
[DllImport("user32.dll")] public static extern int GetMenuItemCount(IntPtr hMenu);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetMenuString(IntPtr hMenu, uint uIDItem, StringBuilder lpString, int nMaxCount, uint uFlag);
[DllImport("user32.dll")] public static extern IntPtr GetSubMenu(IntPtr hMenu, int nPos);
[DllImport("user32.dll")] public static extern uint GetMenuItemID(IntPtr hMenu, int nPos);
[DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
public const uint MF_BYPOSITION = 0x00000400;
}
"@
$before = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$result = [ordered]@{
  mathtype_window_found = $false
  window_titles = @()
  controls = @()
  menus = @()
  errors = @()
}
$word = $null
$doc = $null
function ReadMenu($hMenu, $prefix) {
  if($hMenu -eq [intptr]::Zero){ return }
  $count = [AMWin32Menu]::GetMenuItemCount($hMenu)
  for($i=0; $i -lt $count; $i++){
    $sb = New-Object System.Text.StringBuilder 256
    [void][AMWin32Menu]::GetMenuString($hMenu, [uint32]$i, $sb, 256, [AMWin32Menu]::MF_BYPOSITION)
    $text = $sb.ToString()
    $path = if($prefix){ "$prefix > $text" } else { $text }
    $id = [AMWin32Menu]::GetMenuItemID($hMenu, $i)
    $script:result.menus += [ordered]@{ path=$path; id=$id; position=$i }
    $sub = [AMWin32Menu]::GetSubMenu($hMenu, $i)
    if($sub -ne [intptr]::Zero){ ReadMenu $sub $path }
  }
}
function Walk($el, $depth) {
  if($null -eq $el -or $depth -gt 5){ return }
  $script:result.controls += [ordered]@{
    depth=$depth
    name=$el.Current.Name
    type=$el.Current.ControlType.ProgrammaticName
    class=$el.Current.ClassName
    automation_id=$el.Current.AutomationId
    enabled=$el.Current.IsEnabled
  }
  $walker=[System.Windows.Automation.TreeWalker]::ControlViewWalker
  $child=$walker.GetFirstChild($el)
  while($child -ne $null){
    Walk $child ($depth+1)
    $child=$walker.GetNextSibling($child)
  }
}
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $true
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Add()
  $shape = $doc.InlineShapes.AddOLEObject('Equation.DSMT4')
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 3
  $windows = @(Get-Process MathType -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })
  foreach($p in $windows){
    $result.mathtype_window_found = $true
    $result.window_titles += $p.MainWindowTitle
    $root = [System.Windows.Automation.AutomationElement]::FromHandle([intptr]$p.MainWindowHandle)
    Walk $root 0
    ReadMenu ([AMWin32Menu]::GetMenu([intptr]$p.MainWindowHandle)) ''
    [void][AMWin32Menu]::PostMessage([intptr]$p.MainWindowHandle, 0x111, [intptr]402, [intptr]::Zero)
  }
} catch {
  $result.errors += $_.Exception.Message
} finally {
  $after = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
  foreach($p in $after){ try { [void]$p.CloseMainWindow() } catch {} }
  Start-Sleep -Seconds 2
  $after = @(Get-Process MathType,WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
  foreach($p in $after){ try { Stop-Process -Id $p.Id -Force } catch {} }
}
$result | ConvertTo-Json -Depth 8 -Compress
'''
