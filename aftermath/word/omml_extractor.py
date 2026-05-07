from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
from pathlib import Path
from xml.etree import ElementTree as ET

from aftermath.docx.reader import NS, paragraph_text, read_document_xml
from aftermath.errors import DocxPatchError

NUMBER_RE = re.compile(r"^\s*[\(\uff08]\s*[\dA-Za-z]+(?:[-.]\d+)*\s*[\)\uff09]\s*$")


def extract_omml(input_path: str | Path, with_word_com: bool = True) -> dict:
    input_path = Path(input_path)
    if not input_path.exists():
        raise DocxPatchError(f"input DOCX not found: {input_path}")

    tree, _document_xml = read_document_xml(input_path)
    root = tree.getroot()
    paragraphs = root.findall(".//w:p", NS)
    records: list[dict] = []
    for paragraph_index, paragraph in enumerate(paragraphs, start=1):
        para_text = paragraph_text(paragraph)
        next_text = paragraph_text(paragraphs[paragraph_index]) if paragraph_index < len(paragraphs) else ""
        possible_number = possible_equation_number(para_text, next_text)
        display_omaths = list(paragraph.findall(".//m:oMathPara/m:oMath", NS))
        display_ids = {id(item) for item in display_omaths}
        for omath in paragraph.findall(".//m:oMath", NS):
            raw_xml = ET.tostring(omath, encoding="unicode")
            is_display = id(omath) in display_ids or has_ancestor_like_display(paragraph, omath)
            records.append({
                "equation_index": len(records) + 1,
                "paragraph_index": paragraph_index,
                "range_start": None,
                "range_end": None,
                "raw_omml_xml": raw_xml,
                "nearby_text_before": para_text[:160],
                "nearby_text_after": next_text[:160],
                "possible_equation_number": possible_number,
                "is_inline": not is_display,
                "is_display": is_display,
                "original_hash": hashlib.sha256(raw_xml.encode("utf-8")).hexdigest(),
            })

    if with_word_com:
        merge_word_ranges(records, input_path)

    return {
        "input_path": str(input_path),
        "total_omml": len(records),
        "equations": records,
    }


def write_omml_inventory(input_path: str | Path, out_path: str | Path, with_word_com: bool = True) -> dict:
    inventory = extract_omml(input_path, with_word_com=with_word_com)
    path = Path(out_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(inventory, ensure_ascii=False, indent=2), encoding="utf-8")
    return inventory


def possible_equation_number(current_text: str, next_text: str) -> str | None:
    for text in (current_text, next_text):
        stripped = text.strip()
        if NUMBER_RE.match(stripped):
            return stripped
        match = re.search(r"([\(\uff08]\s*[\dA-Za-z]+(?:[-.]\d+)*\s*[\)\uff09])\s*$", stripped)
        if match:
            return match.group(1)
    return None


def has_ancestor_like_display(paragraph: ET.Element, omath: ET.Element) -> bool:
    # ElementTree has no parent pointer. Re-check each display wrapper by identity.
    for wrapper in paragraph.findall(".//m:oMathPara", NS):
        if any(id(child) == id(omath) for child in wrapper.findall(".//m:oMath", NS)):
            return True
    return False


def merge_word_ranges(records: list[dict], input_path: Path) -> None:
    ranges = word_omath_ranges(input_path)
    for record, range_record in zip(records, ranges):
        record["range_start"] = range_record.get("range_start")
        record["range_end"] = range_record.get("range_end")
        record["word_range_text"] = range_record.get("text")


def word_omath_ranges(input_path: Path) -> list[dict]:
    script = r"""
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8
$path = $env:AFTERMATH_DOCX_PATH
$word = $null
$doc = $null
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($path, $false, $true)
  $items = @()
  for($i = 1; $i -le $doc.OMaths.Count; $i++){
    $om = $doc.OMaths.Item($i)
    $items += [ordered]@{
      equation_index = $i
      range_start = $om.Range.Start
      range_end = $om.Range.End
      text = $om.Range.Text
    }
  }
  $items | ConvertTo-Json -Depth 4 -Compress
} catch {
  @() | ConvertTo-Json -Compress
} finally {
  if($doc -ne $null){ $doc.Close($false) | Out-Null }
  if($word -ne $null){ $word.Quit() | Out-Null }
}
"""
    env = os.environ.copy()
    env["AFTERMATH_DOCX_PATH"] = str(input_path)
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", script],
            text=True,
            encoding="utf-8",
            errors="replace",
            capture_output=True,
            timeout=90,
            env=env,
        )
    except (OSError, subprocess.TimeoutExpired):
        return []
    if result.returncode != 0 or not result.stdout.strip():
        return []
    try:
        payload = json.loads(result.stdout)
    except json.JSONDecodeError:
        return []
    if isinstance(payload, dict):
        return [payload]
    if isinstance(payload, list):
        return payload
    return []
