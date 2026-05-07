from __future__ import annotations

import json
import os
import platform
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.docx.mathtype import build_mathtype_inventory
from aftermath.errors import DocxPatchError

MATHTYPE_CLASSES = ["Equation.DSMT4", "Equation.DSMT3", "MathType.Document", "Equation.3"]
ADDIN_PATH = r"C:\Program Files (x86)\MathType\Office Support\64\MathType Commands 2016.dotm"


def probe_mathtype() -> dict:
    capabilities = {
        "platform": platform.system(),
        "windows": platform.system().lower() == "windows",
        "word_com_available": False,
        "word_version": None,
        "word_build": None,
        "mathtype_installed": False,
        "mathtype_install_path": None,
        "ole_class_available": False,
        "ole_class_type": None,
        "ole_classes": {},
        "word_addin_available": False,
        "word_addin_path": None,
        "word_addin_convert_command_detected": False,
        "word_addin_convert_macro": None,
        "official_bulk_convert_available": False,
        "per_equation_ole_insert_available": False,
        "blank_ole_insert_available": False,
        "range_selection_ole_insert_available": False,
        "source_import_available": False,
        "supported_imports": [],
        "recommended_engine": "unavailable",
        "notes": [],
        "errors": [],
    }
    if not capabilities["windows"]:
        capabilities["errors"].append("MathType official adapter is currently Windows-only.")
        return capabilities

    capabilities.update(run_word_probe())
    capabilities.update(probe_installed_files())
    addin_info = inspect_word_addin_template(Path(ADDIN_PATH))
    capabilities.update(addin_info)
    capabilities["mathtype_installed"] = bool(
        capabilities.get("mathtype_install_path")
        or capabilities.get("ole_classes", {}).get("Equation.DSMT4")
        or capabilities.get("word_addin_available")
    )
    capabilities["ole_class_available"] = bool(capabilities.get("ole_classes", {}).get("Equation.DSMT4"))
    capabilities["ole_class_type"] = "Equation.DSMT4" if capabilities["ole_class_available"] else None
    capabilities["recommended_engine"] = select_engine(capabilities, "auto")
    if capabilities["word_addin_convert_command_detected"] and not capabilities["official_bulk_convert_available"]:
        capabilities["notes"].append(
            "MathType Convert Equations ribbon command was detected, but no non-interactive official bulk API was confirmed."
        )
    if capabilities.get("blank_ole_insert_available") and not capabilities.get("source_import_available"):
        capabilities["notes"].append(
            "Word can create a blank Equation.DSMT4 OLE object, but no official source import route is confirmed."
        )
    elif capabilities["ole_class_available"] and not capabilities["per_equation_ole_insert_available"]:
        capabilities["notes"].append("Equation.DSMT4 is registered, but Word could not create a test OLE object non-interactively.")
    return capabilities


def select_engine(capabilities: dict, requested: str) -> str:
    if requested == "word-addin-bulk":
        return "word_addin_bulk" if capabilities.get("official_bulk_convert_available") else "unavailable"
    if requested == "ole-per-equation":
        if capabilities.get("per_equation_ole_insert_available") and capabilities.get("supported_imports"):
            return "ole_per_equation"
        return "unavailable"
    if capabilities.get("official_bulk_convert_available"):
        return "word_addin_bulk"
    if capabilities.get("per_equation_ole_insert_available") and capabilities.get("supported_imports"):
        return "ole_per_equation"
    return "unavailable"


def convert_doc(
    input_path: str | Path,
    output_path: str | Path,
    engine: str = "auto",
    report_path: str | Path | None = None,
    capabilities: dict | None = None,
) -> dict:
    input_path = Path(input_path)
    output_path = Path(output_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")
    if input_path.resolve() == output_path.resolve():
        raise DocxPatchError("output path must be different from input path")
    capabilities = capabilities or probe_mathtype()
    selected_engine = select_engine(capabilities, engine)
    before = safe_inventory(input_path)
    report = {
        "input_path": str(input_path),
        "output_path": str(output_path) if selected_engine != "unavailable" else None,
        "requested_engine": engine,
        "engine": selected_engine,
        "capabilities": capabilities,
        "word_open_before": before.get("word_com_opened"),
        "word_open_after": None,
        "omaths_before": before.get("omaths_count"),
        "omaths_after": None,
        "inline_shapes_before": before.get("inline_shapes_count"),
        "inline_shapes_after": None,
        "mathtype_like_before": before.get("mathtype_like_count"),
        "mathtype_like_after": None,
        "converted_count": 0,
        "preserved_count": before.get("mathtype_like_count", 0),
        "failed_count": 0,
        "status": "failed",
        "notes": [],
        "per_equation_records": [],
    }

    if selected_engine == "unavailable":
        report["notes"].append("No non-interactive official MathType conversion engine is available.")
        report["notes"].append("Document left unchanged; no output DOCX was created.")
        write_report(report, report_path)
        return report

    if selected_engine == "word_addin_bulk":
        report.update(run_word_addin_bulk(input_path, output_path, capabilities))
    elif selected_engine == "ole_per_equation":
        report.update(run_ole_per_equation(input_path, output_path, capabilities))
    else:
        report["notes"].append(f"Unsupported selected engine: {selected_engine}")

    after = safe_inventory(output_path) if output_path.exists() else {}
    report["word_open_after"] = after.get("word_com_opened")
    report["omaths_after"] = after.get("omaths_count")
    report["inline_shapes_after"] = after.get("inline_shapes_count")
    report["mathtype_like_after"] = after.get("mathtype_like_count")
    validate_conversion_report(report, output_path)
    write_report(report, report_path)
    return report


def convert_one(
    out_path: str | Path,
    latex: str | None = None,
    mathml_path: str | Path | None = None,
    report_path: str | Path | None = None,
    capabilities: dict | None = None,
) -> dict:
    capabilities = capabilities or probe_mathtype()
    report = {
        "output_path": None,
        "engine": select_engine(capabilities, "ole-per-equation"),
        "capabilities": capabilities,
        "status": "failed",
        "source_type": "latex" if latex else "mathml",
        "notes": [],
    }
    if report["engine"] == "unavailable":
        report["notes"].append("No official per-equation MathType import path is available.")
        write_report(report, report_path)
        return report
    report["notes"].append("Per-equation official import is not implemented without a confirmed MathType public import API.")
    write_report(report, report_path)
    return report


def run_word_probe() -> dict:
    script = r"""
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8
$ErrorActionPreference = "Continue"
$result = [ordered]@{
  word_com_available = $false
  word_version = $null
  word_build = $null
  ole_classes = @{}
  addins = @()
  per_equation_ole_insert_available = $false
  blank_ole_insert_available = $false
  range_selection_ole_insert_available = $false
  source_import_available = $false
  ole_insert_error = $null
  range_ole_insert_error = $null
}
foreach($c in @('Equation.DSMT4','Equation.DSMT3','MathType.Document','Equation.3')){
  try {
    $t = [type]::GetTypeFromProgID($c)
    $result.ole_classes[$c] = [bool]$t
  } catch { $result.ole_classes[$c] = $false }
}
$word = $null
$doc = $null
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $result.word_com_available = $true
  $result.word_version = $word.Version
  $result.word_build = $word.Build
  foreach($addin in $word.AddIns){
    $result.addins += [ordered]@{ name = $addin.Name; installed = $addin.Installed; path = $addin.Path }
  }
  $doc = $word.Documents.Add()
  try {
    $shape = $doc.InlineShapes.AddOLEObject('Equation.DSMT4')
    $result.blank_ole_insert_available = $true
    $result.per_equation_ole_insert_available = $true
  } catch {
    $result.ole_insert_error = $_.Exception.Message
  }
  try {
    $doc.Range(0,0).Text = 'x'
    $range = $doc.Range(0,0)
    $range.Select()
    $shape = $word.Selection.InlineShapes.AddOLEObject('Equation.DSMT4')
    $result.range_selection_ole_insert_available = $true
  } catch {
    $result.range_ole_insert_error = $_.Exception.Message
  }
} catch {
  $result.word_error = $_.Exception.Message
} finally {
  if($doc -ne $null){ $doc.Close($false) | Out-Null }
  if($word -ne $null){ $word.Quit() | Out-Null }
}
$result | ConvertTo-Json -Depth 6 -Compress
"""
    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        text=True,
        encoding="utf-8",
        errors="replace",
        capture_output=True,
        timeout=90,
    )
    if result.returncode != 0 or not result.stdout.strip():
        return {"errors": [result.stderr.strip() or "Word COM probe failed"]}
    try:
        return json.loads(result.stdout)
    except json.JSONDecodeError:
        return {"errors": [f"Word COM probe returned invalid JSON: {result.stdout[:200]}"]}


def probe_installed_files() -> dict:
    candidates = [
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "MathType" / "MathType.exe",
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "MathType" / "MathType.exe",
    ]
    for path in candidates:
        if path.exists():
            return {"mathtype_install_path": str(path)}
    return {"mathtype_install_path": None}


def inspect_word_addin_template(path: Path) -> dict:
    info = {
        "word_addin_available": path.exists(),
        "word_addin_path": str(path) if path.exists() else None,
        "word_addin_convert_command_detected": False,
        "word_addin_convert_macro": None,
        "official_bulk_convert_available": False,
    }
    if not path.exists():
        return info
    try:
        with zipfile.ZipFile(path, "r") as zf:
            for name in ("customUI/customUI.xml", "customUI/CustomUI14.xml"):
                if name not in zf.namelist():
                    continue
                text = zf.read(name).decode("utf-8", errors="ignore")
                if "MTCommand_OnConvertEquations" in text:
                    info["word_addin_convert_command_detected"] = True
                    info["word_addin_convert_macro"] = "MTCommand_OnConvertEquations"
    except zipfile.BadZipFile:
        pass
    return info


def safe_inventory(path: Path) -> dict:
    if not path.exists():
        return {}
    inventory = build_mathtype_inventory(path, with_word_com=True)
    return {
        "word_com_opened": inventory.get("word_com_opened"),
        "omaths_count": inventory.get("omaths_count"),
        "inline_shapes_count": inventory.get("inline_shapes_count"),
        "paragraphs_count": inventory.get("paragraphs_count"),
        "mathtype_like_count": inventory.get("mathtype_like_count"),
        "ole_object_count": inventory.get("ole_object_count"),
    }


def run_word_addin_bulk(input_path: Path, output_path: Path, capabilities: dict) -> dict:
    # Kept intentionally conservative. The installed MathType ribbon exposes a dialog command,
    # but v0.4.0 only runs non-interactive official paths.
    return {
        "status": "failed",
        "failed_count": 1,
        "notes": ["MathType add-in conversion command appears dialog-based; non-interactive bulk conversion is unavailable."],
    }


def run_ole_per_equation(input_path: Path, output_path: Path, capabilities: dict) -> dict:
    return {
        "status": "failed",
        "failed_count": 1,
        "notes": ["Official per-equation MathType import API is unavailable; no OLE objects were generated."],
    }


def validate_conversion_report(report: dict, output_path: Path) -> None:
    if not output_path.exists():
        report["status"] = "failed"
        return
    if not report.get("word_open_after"):
        report["status"] = "failed"
        report.setdefault("notes", []).append("Output document could not be opened by Word COM.")
        try:
            output_path.unlink()
            report["output_path"] = None
            report["notes"].append("Invalid output document was deleted.")
        except OSError:
            report["notes"].append("Invalid output document could not be deleted.")
        return
    before_omaths = report.get("omaths_before") or 0
    after_omaths = report.get("omaths_after") if report.get("omaths_after") is not None else before_omaths
    before_mt = report.get("mathtype_like_before") or 0
    after_mt = report.get("mathtype_like_after") if report.get("mathtype_like_after") is not None else before_mt
    if after_omaths < before_omaths and after_mt > before_mt:
        report["status"] = "success"
        report["converted_count"] = before_omaths - after_omaths
    elif after_omaths < before_omaths or after_mt > before_mt:
        report["status"] = "partial"
    else:
        report["status"] = "failed"
        report.setdefault("notes", []).append("Conversion ineffective: OMaths did not decrease and MathType/OLE count did not increase.")


def write_report(report: dict, report_path: str | Path | None) -> None:
    if not report_path:
        return
    path = Path(report_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    md = path.with_suffix(".md")
    lines = [
        "# AfterMath MathType Official Adapter Report",
        "",
        f"- Input: `{report.get('input_path')}`",
        f"- Output: `{report.get('output_path')}`",
        f"- Engine: {report.get('engine')}",
        f"- Status: {report.get('status')}",
        f"- OMaths before/after: {report.get('omaths_before')} / {report.get('omaths_after')}",
        f"- InlineShapes before/after: {report.get('inline_shapes_before')} / {report.get('inline_shapes_after')}",
        f"- MathType-like before/after: {report.get('mathtype_like_before')} / {report.get('mathtype_like_after')}",
        f"- Converted: {report.get('converted_count')}",
        f"- Preserved: {report.get('preserved_count')}",
        f"- Failed: {report.get('failed_count')}",
        "",
        "## Notes",
        "",
    ]
    for note in report.get("notes", []):
        lines.append(f"- {note}")
    md.write_text("\n".join(lines) + "\n", encoding="utf-8")
