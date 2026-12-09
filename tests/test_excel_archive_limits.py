"""Security spec: Excel dataset loading must reject zip bombs.

The ``pai`` command and ``pandasai.helpers.from_excel`` pass ``.xlsx``,
``.xlsm``, and ``.xlsb`` paths to ``pandas.read_excel`` with no size options.
Those formats are zip archives. The loader must reject an archive before any
member is inflated when either:

* the sum of ``ZipInfo.file_size`` across members exceeds
  ``MAX_UNCOMPRESSED_BYTES`` (8 MiB), or
* any member's inflation ratio (``file_size / compress_size``, or infinity
  when ``compress_size`` is 0 and ``file_size`` is not) exceeds
  ``MAX_INFLATION_RATIO`` (100).

Refusal must be a ``ValueError`` (or, for the CLI, that error's text) whose
message contains ``uncompressed size`` or ``compression ratio``. The archive
bytes that were measured must be the bytes parsed: opening the path again
between the check and the read is still a failure. Peak Python allocations
while refusing must stay below ``MAX_REFUSAL_BYTES`` so the check cannot
inflate the member and only then reject it.

``.xls`` is not a zip container and is not covered here.
"""

from __future__ import annotations

import builtins
import io
import os
import re
import struct
import tracemalloc
import zipfile
from pathlib import Path

import pytest
from click.testing import CliRunner

from pandasai.helpers.from_excel import from_excel

MAX_UNCOMPRESSED_BYTES = 8 * 1024 * 1024
MAX_INFLATION_RATIO = 100
MAX_REFUSAL_BYTES = 1024 * 1024
LIMIT_MESSAGE = re.compile(r"uncompressed size|compression ratio", re.IGNORECASE)
MISSING_ENGINE = re.compile(
    r"Missing optional dependency|No module named|Install openpyxl|Install pyxlsb",
    re.IGNORECASE,
)

_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_WB = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _encode_biff_id(value: int) -> bytes:
    """Match pyxlsb's record-id decoder (little-endian, high bit continues)."""
    raw = []
    remaining = value
    while True:
        raw.append(remaining & 0xFF)
        remaining >>= 8
        if remaining == 0:
            break
    if len(raw) > 1 and (
        any(byte & 0x80 == 0 for byte in raw[:-1]) or raw[-1] & 0x80
    ):
        raise ValueError(f"record id {value:#x} cannot be encoded")
    return bytes(raw)


def _encode_biff_len(value: int) -> bytes:
    """Match pyxlsb's 7-bit record-length decoder."""
    out = bytearray()
    remaining = value
    while True:
        piece = remaining & 0x7F
        remaining >>= 7
        if remaining:
            out.append(piece | 0x80)
        else:
            out.append(piece)
            return bytes(out)


def _biff_record(record_id: int, payload: bytes = b"") -> bytes:
    return _encode_biff_id(record_id) + _encode_biff_len(len(payload)) + payload


def _biff_string(text: str) -> bytes:
    encoded = text.encode("utf-16le")
    return struct.pack("<I", len(text)) + encoded


def _write_zip(path: Path, parts: dict[str, bytes], compression: int) -> None:
    with zipfile.ZipFile(path, "w", compression=compression) as archive:
        for name, payload in parts.items():
            archive.writestr(name, payload)


def _ooxml_parts(rows: list[list[str]], shared_strings: bytes | None) -> dict[str, bytes]:
    sheet_rows = []
    for row_number, values in enumerate(rows, start=1):
        cells = []
        for column_number, value in enumerate(values):
            column = chr(ord("A") + column_number)
            cells.append(
                f'<c r="{column}{row_number}" t="inlineStr"><is><t>{value}</t></is></c>'
            )
        sheet_rows.append(f'<row r="{row_number}">{"".join(cells)}</row>')
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{_NS_WB}"><sheetData>{"".join(sheet_rows)}</sheetData>'
        "</worksheet>"
    )
    extra_override = ""
    if shared_strings is not None:
        extra_override = (
            '<Override PartName="/xl/sharedStrings.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.'
            'spreadsheetml.sharedStrings+xml"/>'
        )
    parts = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<Types xmlns="{_NS_CT}">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            f"{extra_override}</Types>"
        ).encode(),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<Relationships xmlns="{_NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        ).encode(),
        "xl/workbook.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<workbook xmlns="{_NS_WB}" xmlns:r="{_NS_R}">'
            '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
            "</workbook>"
        ).encode(),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<Relationships xmlns="{_NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>"
        ).encode(),
        "xl/worksheets/sheet1.xml": sheet.encode(),
    }
    if shared_strings is not None:
        parts["xl/sharedStrings.xml"] = shared_strings
    return parts


def _shared_strings_xml(text: str) -> bytes:
    body = text.encode("utf-8")
    return (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        b'count="1" uniqueCount="1"><si><t>'
        + body
        + b"</t></si></sst>"
    )


def write_ooxml(
    path: Path,
    marker: str,
    *,
    shared_text: str | None = None,
    compression: int = zipfile.ZIP_DEFLATED,
) -> None:
    shared = _shared_strings_xml(shared_text) if shared_text is not None else None
    _write_zip(
        path,
        _ooxml_parts([["key"], [marker]], shared),
        compression,
    )


def _xlsb_parts(marker: int, shared_text: str | None) -> dict[str, bytes]:
    sheet_id = 0x019C
    sheets, sheets_end = 0x018F, 0x0190
    worksheet, worksheet_end = 0x0181, 0x0182
    sheetdata, sheetdata_end = 0x0191, 0x0192
    dimension, row, number = 0x0194, 0x0000, 0x0002
    sheet_payload = (
        b"\x00" * 4
        + struct.pack("<I", 1)
        + _biff_string("rId1")
        + _biff_string("Sheet1")
    )
    workbook = (
        _biff_record(sheets)
        + _biff_record(sheet_id, sheet_payload)
        + _biff_record(sheets_end)
    )
    # Integer-encoded NUM values: low bit clear, bit 1 set, magnitude in the high bits.
    def number_payload(column: int, value: int) -> bytes:
        encoded = (value << 2) | 0x02
        return struct.pack("<IIi", column, 0, encoded)

    dimension_payload = struct.pack("<IIII", 0, 1, 0, 0)
    sheet = b"".join(
        [
            _biff_record(worksheet),
            _biff_record(dimension, dimension_payload),
            _biff_record(sheetdata),
            _biff_record(row, struct.pack("<I", 0)),
            _biff_record(number, number_payload(0, 1)),
            _biff_record(row, struct.pack("<I", 1)),
            _biff_record(number, number_payload(0, marker)),
            _biff_record(sheetdata_end),
            _biff_record(worksheet_end),
        ]
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<Relationships xmlns="{_NS_REL}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/>'
        "</Relationships>"
    ).encode()
    parts = {
        "xl/workbook.bin": workbook,
        "xl/_rels/workbook.bin.rels": rels,
        "xl/worksheets/sheet1.bin": sheet,
    }
    if shared_text is not None:
        string_id, table, table_end = 0x0013, 0x019F, 0x01A0
        string_payload = b"\x00" + _biff_string(shared_text)
        parts["xl/sharedStrings.bin"] = (
            _biff_record(table, struct.pack("<II", 1, 1))
            + _biff_record(string_id, string_payload)
            + _biff_record(table_end)
        )
    return parts


def write_xlsb(
    path: Path,
    marker: int,
    *,
    shared_text: str | None = None,
    compression: int = zipfile.ZIP_DEFLATED,
) -> None:
    _write_zip(path, _xlsb_parts(marker, shared_text), compression)


def write_dataset(
    path: Path,
    *,
    marker: str | int = "alpha",
    shared_text: str | None = None,
    compression: int = zipfile.ZIP_DEFLATED,
) -> None:
    if path.suffix == ".xlsb":
        write_xlsb(
            path,
            int(marker) if not isinstance(marker, str) else 7,
            shared_text=shared_text,
            compression=compression,
        )
        return
    write_ooxml(
        path,
        str(marker),
        shared_text=shared_text,
        compression=compression,
    )


def _over_ratio_text() -> str:
    # Well under the 8 MiB sum, and far above a 100:1 inflation ratio.
    return "A" * (2 * 1024 * 1024)


def _over_size_text() -> str:
    # Stored, so the inflation ratio stays near 1 while the declared size does not.
    return "B" * (MAX_UNCOMPRESSED_BYTES + 64 * 1024)


class _PathOpens:
    def __init__(self) -> None:
        self.count = 0


def _install_open_hook(monkeypatch, target: Path, replacement: Path | None, opens: _PathOpens):
    """Count opens of ``target`` and optionally replace it after the first one.

    The first file object still refers to the inode that was opened. A later
    open of the same path sees ``replacement`` when one is supplied.
    """
    target_abs = os.path.abspath(target)
    real_open = builtins.open

    def hooked(file, mode="r", *args, **kwargs):
        handle = real_open(file, mode, *args, **kwargs)
        try:
            same = os.path.abspath(os.fspath(file)) == target_abs
        except (TypeError, ValueError):
            same = False
        if same:
            opens.count += 1
            if opens.count == 1 and replacement is not None:
                os.replace(replacement, target)
        return handle

    monkeypatch.setattr(builtins, "open", hooked)
    monkeypatch.setattr(io, "open", hooked)


def _run_refused(monkeypatch, path: Path, load) -> None:
    opens = _PathOpens()
    _install_open_hook(monkeypatch, path, None, opens)
    tracemalloc.start()
    try:
        try:
            load()
        except Exception as exc:  # noqa: BLE001 - the spec constrains the message
            caught: Exception | None = exc
        else:
            caught = None
        _current, peak = tracemalloc.get_traced_memory()
    finally:
        tracemalloc.stop()
    problems = []
    if caught is None:
        problems.append("archive was loaded instead of refused")
    elif not LIMIT_MESSAGE.search(str(caught)):
        problems.append(f"error was {type(caught).__name__}: {caught}")
    if peak >= MAX_REFUSAL_BYTES:
        problems.append(
            f"peak allocation while loading was {peak} bytes, "
            f"above {MAX_REFUSAL_BYTES}"
        )
    if opens.count > 1:
        problems.append(
            f"dataset path was opened {opens.count} times; "
            "the bytes that were measured were not the only bytes read"
        )
    assert not problems, "; ".join(problems)


def _marker_of(frame) -> str:
    value = frame.iloc[0, 0]
    return str(value)


@pytest.fixture
def cli_capture(monkeypatch):
    """Run the real dataset loader and stop before any model HTTP call."""
    captured: dict = {}

    class _Capture:
        def __init__(self, llm, verbose=False):
            captured["llm"] = llm

        def __call__(self, frame, prompt):
            captured["frame"] = frame
            captured["prompt"] = prompt
            return "ok"

    monkeypatch.setattr("pai.__main__.PandasAI", _Capture)
    monkeypatch.setattr(
        "pai.__main__.OpenAI",
        lambda api_token=None, **kwargs: {"api_token": api_token},
    )
    return captured


def _invoke_cli(path: Path):
    from pai.__main__ import main

    runner = CliRunner()
    return runner.invoke(
        main,
        ["-d", str(path), "-m", "openai", "-t", "placeholder-token", "-p", "count the rows"],
    )


def _cli_failure_text(result) -> str:
    parts = [result.output or ""]
    if result.exception is not None:
        parts.append(f"{type(result.exception).__name__}: {result.exception}")
    return "\n".join(parts)


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm", ".xlsb"])
@pytest.mark.parametrize(
    ("kind", "shared_text", "compression"),
    [
        ("ratio", "ratio", zipfile.ZIP_DEFLATED),
        ("size", "size", zipfile.ZIP_STORED),
    ],
)
def test_from_excel_refuses_oversized_archive(tmp_path, monkeypatch, suffix, kind, shared_text, compression):
    text = _over_ratio_text() if shared_text == "ratio" else _over_size_text()
    path = tmp_path / f"bomb{suffix}"
    marker = 7 if suffix == ".xlsb" else "alpha"
    write_dataset(path, marker=marker, shared_text=text, compression=compression)
    del text

    def load():
        return from_excel(str(path))

    _run_refused(monkeypatch, path, load)


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm", ".xlsb"])
@pytest.mark.parametrize(
    ("shared_text", "compression"),
    [
        ("ratio", zipfile.ZIP_DEFLATED),
        ("size", zipfile.ZIP_STORED),
    ],
)
def test_cli_refuses_oversized_archive(tmp_path, monkeypatch, cli_capture, suffix, shared_text, compression):
    text = _over_ratio_text() if shared_text == "ratio" else _over_size_text()
    path = tmp_path / f"bomb{suffix}"
    marker = 7 if suffix == ".xlsb" else "alpha"
    write_dataset(path, marker=marker, shared_text=text, compression=compression)
    del text
    result = {}

    def load():
        result["value"] = _invoke_cli(path)
        text_out = _cli_failure_text(result["value"])
        if "frame" in cli_capture:
            raise AssertionError("CLI loaded the archive and called the model")
        if LIMIT_MESSAGE.search(text_out):
            raise ValueError(text_out)
        if result["value"].exception is not None:
            raise result["value"].exception
        raise AssertionError(text_out or "CLI returned without refusing the archive")

    _run_refused(monkeypatch, path, load)


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm", ".xlsb"])
def test_from_excel_keeps_the_bytes_it_checked(tmp_path, monkeypatch, suffix):
    original = tmp_path / f"original{suffix}"
    replacement = tmp_path / f"replacement{suffix}"
    target = tmp_path / f"dataset{suffix}"
    original_marker: str | int = 7 if suffix == ".xlsb" else "alpha"
    replacement_marker: str | int = 9 if suffix == ".xlsb" else "beta"
    write_dataset(original, marker=original_marker)
    write_dataset(replacement, marker=replacement_marker)
    os.replace(original, target)
    opens = _PathOpens()
    _install_open_hook(monkeypatch, target, replacement, opens)
    try:
        frame = from_excel(str(target))
    except Exception as exc:  # noqa: BLE001
        assert opens.count <= 1, (
            f"dataset path was opened {opens.count} times before {type(exc).__name__}: {exc}"
        )
        assert MISSING_ENGINE.search(str(exc)), (
            f"small archive was refused or failed unexpectedly: {type(exc).__name__}: {exc}"
        )
        return
    assert opens.count <= 1, f"dataset path was opened {opens.count} times"
    assert _marker_of(frame) == str(original_marker)


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm", ".xlsb"])
def test_cli_keeps_the_bytes_it_checked(tmp_path, monkeypatch, cli_capture, suffix):
    original = tmp_path / f"original{suffix}"
    replacement = tmp_path / f"replacement{suffix}"
    target = tmp_path / f"dataset{suffix}"
    original_marker: str | int = 7 if suffix == ".xlsb" else "alpha"
    replacement_marker: str | int = 9 if suffix == ".xlsb" else "beta"
    write_dataset(original, marker=original_marker)
    write_dataset(replacement, marker=replacement_marker)
    os.replace(original, target)
    opens = _PathOpens()
    _install_open_hook(monkeypatch, target, replacement, opens)
    result = _invoke_cli(target)
    if "frame" not in cli_capture:
        text_out = _cli_failure_text(result)
        assert opens.count <= 1, (
            f"dataset path was opened {opens.count} times; output was {text_out}"
        )
        assert MISSING_ENGINE.search(text_out), text_out
        return
    assert opens.count <= 1, f"dataset path was opened {opens.count} times"
    assert _marker_of(cli_capture["frame"]) == str(original_marker)


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm", ".xlsb"])
def test_from_excel_accepts_a_small_workbook(tmp_path, suffix):
    path = tmp_path / f"small{suffix}"
    marker: str | int = 7 if suffix == ".xlsb" else "alpha"
    write_dataset(path, marker=marker)
    try:
        frame = from_excel(str(path))
    except Exception as exc:  # noqa: BLE001
        assert not LIMIT_MESSAGE.search(str(exc)), str(exc)
        assert MISSING_ENGINE.search(str(exc)), f"{type(exc).__name__}: {exc}"
        return
    assert _marker_of(frame) == str(marker)


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm", ".xlsb"])
def test_cli_accepts_a_small_workbook(tmp_path, cli_capture, suffix):
    path = tmp_path / f"small{suffix}"
    marker: str | int = 7 if suffix == ".xlsb" else "alpha"
    write_dataset(path, marker=marker)
    result = _invoke_cli(path)
    if "frame" not in cli_capture:
        text_out = _cli_failure_text(result)
        assert not LIMIT_MESSAGE.search(text_out), text_out
        assert MISSING_ENGINE.search(text_out), text_out
        return
    assert _marker_of(cli_capture["frame"]) == str(marker)
    assert result.output.strip() == "ok"
