from __future__ import annotations

import base64
import hashlib
import os
import re
import zipfile
from pathlib import Path

NAME = "aftermath"
ROOT = Path(__file__).resolve().parent
VERSION = "0.1.0"
SUMMARY = "Open-source bridge for converting LaTeX/MathML into editable Word equations."

pyproject = ROOT / "pyproject.toml"
if pyproject.exists():
    match = re.search(r'^version\s*=\s*"([^"]+)"', pyproject.read_text(encoding="utf-8"), re.MULTILINE)
    if match:
        VERSION = match.group(1)

DIST_INFO = f"{NAME}-{VERSION}.dist-info"


def get_requires_for_build_wheel(config_settings=None):
    return []


def get_requires_for_build_editable(config_settings=None):
    return []


def prepare_metadata_for_build_wheel(metadata_directory, config_settings=None):
    return _write_metadata_dir(Path(metadata_directory))


def prepare_metadata_for_build_editable(metadata_directory, config_settings=None):
    return _write_metadata_dir(Path(metadata_directory))


def build_wheel(wheel_directory, config_settings=None, metadata_directory=None):
    wheel_name = _wheel_name()
    wheel_path = Path(wheel_directory) / wheel_name
    records: list[tuple[str, str, str]] = []
    with zipfile.ZipFile(wheel_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in sorted((ROOT / "aftermath").rglob("*")):
            if path.is_file() and "__pycache__" not in path.parts:
                arcname = path.relative_to(ROOT).as_posix()
                _write_file(zf, arcname, path.read_bytes(), records)
        _write_dist_info(zf, records)
        _write_record(zf, records)
    return wheel_name


def build_editable(wheel_directory, config_settings=None, metadata_directory=None):
    wheel_name = _wheel_name()
    wheel_path = Path(wheel_directory) / wheel_name
    records: list[tuple[str, str, str]] = []
    with zipfile.ZipFile(wheel_path, "w", zipfile.ZIP_DEFLATED) as zf:
        _write_file(zf, f"__editable__.{NAME}.pth", str(ROOT).replace("\\", "\\\\").encode("utf-8") + b"\n", records)
        _write_dist_info(zf, records)
        _write_record(zf, records)
    return wheel_name


def _write_metadata_dir(base: Path) -> str:
    dist = base / DIST_INFO
    dist.mkdir(parents=True, exist_ok=True)
    (dist / "METADATA").write_text(_metadata(), encoding="utf-8")
    (dist / "WHEEL").write_text(_wheel(), encoding="utf-8")
    (dist / "entry_points.txt").write_text(_entry_points(), encoding="utf-8")
    return DIST_INFO


def _write_dist_info(zf: zipfile.ZipFile, records: list[tuple[str, str, str]]) -> None:
    _write_file(zf, f"{DIST_INFO}/METADATA", _metadata().encode("utf-8"), records)
    _write_file(zf, f"{DIST_INFO}/WHEEL", _wheel().encode("utf-8"), records)
    _write_file(zf, f"{DIST_INFO}/entry_points.txt", _entry_points().encode("utf-8"), records)
    _write_file(zf, f"{DIST_INFO}/top_level.txt", b"aftermath\n", records)


def _write_file(zf: zipfile.ZipFile, arcname: str, data: bytes, records: list[tuple[str, str, str]]) -> None:
    zf.writestr(arcname, data)
    records.append((arcname, _hash(data), str(len(data))))


def _write_record(zf: zipfile.ZipFile, records: list[tuple[str, str, str]]) -> None:
    record_path = f"{DIST_INFO}/RECORD"
    lines = [f"{path},{digest},{size}" for path, digest, size in records]
    lines.append(f"{record_path},,")
    zf.writestr(record_path, "\n".join(lines) + "\n")


def _metadata() -> str:
    readme = _read_readme()
    return (
        "Metadata-Version: 2.1\n"
        f"Name: {NAME}\n"
        f"Version: {VERSION}\n"
        f"Summary: {SUMMARY}\n"
        "Requires-Python: >=3.10\n"
        "License: MIT\n"
        "Author: AfterMath contributors\n"
        "Keywords: docx,omml,latex,mathml,word,equations\n"
        "Classifier: Programming Language :: Python :: 3\n"
        "Classifier: License :: OSI Approved :: MIT License\n"
        "Classifier: Operating System :: OS Independent\n"
        "Classifier: Topic :: Text Processing :: Markup\n"
        "Description-Content-Type: text/markdown\n"
        "\n"
        f"{readme}\n"
    )


def _wheel() -> str:
    return (
        "Wheel-Version: 1.0\n"
        "Generator: aftermath-build-backend\n"
        "Root-Is-Purelib: true\n"
        "Tag: py3-none-any\n"
    )


def _entry_points() -> str:
    return "[console_scripts]\naftermath = aftermath.cli:main\n"


def _wheel_name() -> str:
    return f"{_normalize(NAME)}-{VERSION}-py3-none-any.whl"


def _normalize(name: str) -> str:
    return re.sub(r"[-_.]+", "_", name).lower()


def _hash(data: bytes) -> str:
    digest = hashlib.sha256(data).digest()
    encoded = base64.urlsafe_b64encode(digest).rstrip(b"=").decode("ascii")
    return f"sha256={encoded}"


def _read_readme() -> str:
    path = ROOT / "README.md"
    if not path.exists():
        return SUMMARY
    return path.read_text(encoding="utf-8")
