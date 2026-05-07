from __future__ import annotations

import json
from pathlib import Path

from aftermath.equation_ir import omml_xml_to_ir_record
from aftermath.word.omml_extractor import extract_omml


def reverse_docx_to_ir(input_path: str | Path, with_word_com: bool = True) -> dict:
    inventory = extract_omml(input_path, with_word_com=with_word_com)
    records = []
    ok_count = 0
    partial_count = 0
    failed_count = 0
    for item in inventory["equations"]:
        ir_record = omml_xml_to_ir_record(item["raw_omml_xml"])
        status = ir_record["reconstruction_status"]
        if status == "ok":
            ok_count += 1
        elif status == "partial":
            partial_count += 1
        else:
            failed_count += 1
        records.append({
            **{key: value for key, value in item.items() if key != "raw_omml_xml"},
            "raw_omml_xml": item["raw_omml_xml"],
            **ir_record,
        })
    return {
        "input_path": inventory["input_path"],
        "total_omml": inventory["total_omml"],
        "reconstructed_count": ok_count,
        "partial_count": partial_count,
        "failed_count": failed_count,
        "equations": records,
    }


def write_reverse_ir(input_path: str | Path, out_path: str | Path, with_word_com: bool = True) -> dict:
    payload = reverse_docx_to_ir(input_path, with_word_com=with_word_com)
    path = Path(out_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload
