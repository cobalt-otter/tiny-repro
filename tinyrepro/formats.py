"""Load bounded plain tables and render subsets of their original data rows."""

import csv
import io
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol, Sequence


MAX_INPUT_BYTES = 8 * 1024 * 1024
MAX_ROWS = 10_000
MAX_COLUMNS = 256
MAX_CELLS = 250_000
MAX_CSV_FIELD = 131_072
UTF8_BOM = b"\xef\xbb\xbf"


class Table(Protocol):
    @property
    def headers(self) -> tuple[str, ...]: ...

    @property
    def row_count(self) -> int: ...

    def render(self, indices: Sequence[int]) -> bytes: ...

    def column_types(self, indices: Sequence[int]) -> tuple[tuple[str, ...], ...]: ...


def check_indices(indices: Sequence[int], row_count: int) -> tuple[int, ...]:
    selection = tuple(indices)
    previous = -1
    for index in selection:
        if type(index) is not int or not previous < index < row_count:
            raise ValueError("data row indices must be in range and strictly increasing")
        previous = index
    return selection


def check_headers(headers: tuple[str, ...]) -> None:
    if not headers or any(header == "" for header in headers):
        raise ValueError("table header must contain nonempty text column names")
    if len(set(headers)) != len(headers):
        raise ValueError("table header contains duplicate column names")
    check_dimensions(len(headers), 0)


def check_dimensions(columns: int, rows: int) -> None:
    if columns > MAX_COLUMNS:
        raise ValueError(f"table exceeds the {MAX_COLUMNS:,}-column limit")
    if rows > MAX_ROWS:
        raise ValueError(f"table exceeds the {MAX_ROWS:,}-data-row limit")
    if columns * (rows + 1) > MAX_CELLS:
        raise ValueError(f"table exceeds the {MAX_CELLS:,}-cell limit, including the header")


@dataclass(frozen=True)
class _CsvTable:
    headers: tuple[str, ...]
    header_record: bytes
    records: tuple[bytes, ...]

    @property
    def row_count(self) -> int:
        return len(self.records)

    def render(self, indices: Sequence[int]) -> bytes:
        indices = check_indices(indices, self.row_count)
        parts = [self.header_record]
        for index in indices:
            record = self.records[index]
            # A newly adjacent blank LF record would merge with a bare CR.
            # Complete the preceding CRLF first so the blank row survives.
            if record == b"\n" and parts[-1].endswith(b"\r"):
                parts.append(b"\n")
            parts.append(record)
        return b"".join(parts)

    def column_types(self, indices: Sequence[int]) -> tuple[tuple[str, ...], ...]:
        check_indices(indices, self.row_count)
        return (("text",),) * len(self.headers)


def _read_csv(data: bytes) -> _CsvTable:
    bom = UTF8_BOM if data.startswith(UTF8_BOM) else b""
    try:
        text = data[len(bom):].decode("utf-8")
    except UnicodeDecodeError as exc:
        raise ValueError("CSV must be UTF-8") from exc
    if "\0" in text:
        raise ValueError("CSV contains a NUL character")

    with io.StringIO(text, newline="") as stream:
        reader = csv.reader(stream, strict=True)
        try:
            headers = tuple(next(reader, ()))
            check_headers(headers)
            if any(len(field) > MAX_CSV_FIELD for field in headers):
                raise ValueError("CSV header exceeds the field length limit")
            offset = stream.tell()
            header_record = bom + text[:offset].encode("utf-8")
            records = []
            for row_number, fields in enumerate(reader, start=1):
                check_dimensions(len(headers), row_number)
                # A blank physical record represents an empty field in a one-column table.
                if len(fields) != len(headers) and (fields or len(headers) != 1):
                    raise ValueError(f"CSV data row {row_number} has the wrong number of columns")
                if any(len(field) > MAX_CSV_FIELD for field in fields):
                    raise ValueError(f"CSV data row {row_number} exceeds the field length limit")
                end = stream.tell()
                records.append(text[offset:end].encode("utf-8"))
                offset = end
        except csv.Error as exc:
            raise ValueError(f"invalid CSV at physical line {reader.line_num}: {exc}") from exc
    return _CsvTable(headers, header_record, tuple(records))


def load_bytes(data: bytes, suffix: str) -> Table:
    """Load a byte snapshot using its .csv or .xlsx filename suffix."""
    if len(data) > MAX_INPUT_BYTES:
        raise ValueError(f"input exceeds the {MAX_INPUT_BYTES:,}-byte size limit")
    suffix = suffix.lower()
    if suffix == ".csv":
        return _read_csv(data)
    if suffix == ".xlsx":
        from .xlsx import read_xlsx

        return read_xlsx(data)
    raise ValueError("unsupported input extension; use .csv or .xlsx")


def load_table(path: Path) -> Table:
    """Load a regular CSV or XLSX file without modifying it."""
    try:
        if not path.is_file():
            raise ValueError("input must be a regular file")
        with path.open("rb") as stream:
            data = stream.read(MAX_INPUT_BYTES + 1)
    except OSError as exc:
        raise ValueError(f"could not read input file: {exc.strerror or exc}") from exc
    return load_bytes(data, path.suffix)
