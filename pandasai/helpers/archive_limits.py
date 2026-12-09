"""
Size limits for compressed dataset files.

Spreadsheet formats such as xlsx, xlsm and xlsb are zip archives, and a small
archive can declare members that inflate to gigabytes. These helpers refuse such
files before any member is decompressed.
"""
from __future__ import annotations

import io
import zipfile
from typing import IO

MAX_UNCOMPRESSED_BYTES = 8 * 1024 * 1024
MAX_INFLATION_RATIO = 100


_COPY_CHUNK_BYTES = 64 * 1024


def _check_declared_sizes(
    archive: zipfile.ZipFile, max_uncompressed_bytes: int, max_inflation_ratio: float
) -> None:
    total = 0
    for info in archive.infolist():
        total += info.file_size
        if total > max_uncompressed_bytes:
            raise ValueError(
                "Archive uncompressed size exceeds the limit of "
                f"{max_uncompressed_bytes} bytes."
            )
        if info.file_size and (
            info.compress_size == 0
            or info.file_size / info.compress_size > max_inflation_ratio
        ):
            raise ValueError(
                f"Archive member {info.filename!r} compression ratio "
                f"exceeds the limit of {max_inflation_ratio}."
            )


def bounded_zip_copy(
    stream: IO[bytes],
    max_uncompressed_bytes: int = MAX_UNCOMPRESSED_BYTES,
    max_inflation_ratio: float = MAX_INFLATION_RATIO,
) -> IO[bytes] | None:
    """
    Check the zip archive in ``stream`` and return a size-safe copy of it.

    The archive is refused with ValueError, before any member is inflated, when
    the sizes declared in its central directory sum to more than
    ``max_uncompressed_bytes`` or any member's declared inflation ratio exceeds
    ``max_inflation_ratio``.

    Declared sizes alone are not enough: ``ZipExtFile.read()`` with no size
    inflates a member's whole deflate stream before truncating it to the
    declared size. So each member is copied with bounded reads, which stop at
    the declared size, into an in-memory stored archive. Parse the returned
    copy, never ``stream`` again.

    Args:
        stream (IO[bytes]): A seekable binary stream, used as is and not reopened
        max_uncompressed_bytes (int): Limit on the sum of member sizes
        max_inflation_ratio (float): Limit on any member's size / compressed size

    Returns (IO[bytes] | None): The copy, positioned at its start, or None if
        ``stream`` is not a zip archive (its position is then restored)
    """

    start = stream.tell()
    try:
        archive = zipfile.ZipFile(stream)
    except zipfile.BadZipFile:
        stream.seek(start)
        return None

    copy = io.BytesIO()
    with archive, zipfile.ZipFile(copy, "w", zipfile.ZIP_STORED) as target:
        _check_declared_sizes(archive, max_uncompressed_bytes, max_inflation_ratio)
        for info in archive.infolist():
            entry = zipfile.ZipInfo(info.filename, info.date_time)
            entry.external_attr = info.external_attr
            with archive.open(info) as source, target.open(entry, "w") as sink:
                written = 0
                while True:
                    chunk = source.read(_COPY_CHUNK_BYTES)
                    if not chunk:
                        break
                    written += len(chunk)
                    if written > info.file_size:
                        raise ValueError(
                            f"Archive member {info.filename!r} uncompressed size "
                            "exceeds its declared size."
                        )
                    sink.write(chunk)
    copy.seek(0)
    return copy


class _CappedReader(io.RawIOBase):
    def __init__(self, stream: IO[bytes], max_bytes: int):
        self._stream = stream
        self._max_bytes = max_bytes
        self._total = 0

    def readable(self) -> bool:
        return True

    def readinto(self, buffer) -> int:
        view = memoryview(buffer)
        allowed = self._max_bytes - self._total + 1
        count = self._stream.readinto(view[: min(len(view), allowed)])
        self._total += count
        if self._total > self._max_bytes:
            raise ValueError(
                "Decompressed uncompressed size exceeds the limit of "
                f"{self._max_bytes} bytes."
            )
        return count


def capped_stream(
    stream: IO[bytes], max_bytes: int = MAX_UNCOMPRESSED_BYTES
) -> IO[bytes]:
    """
    Wrap a decompressing stream so reading past ``max_bytes`` raises ValueError.

    Args:
        stream (IO[bytes]): A binary stream such as ``gzip.GzipFile``
        max_bytes (int): Maximum number of bytes that may be read

    Returns (IO[bytes]): A buffered binary stream
    """

    return io.BufferedReader(_CappedReader(stream, max_bytes))
