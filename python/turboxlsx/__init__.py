from __future__ import annotations

from collections.abc import Iterable, Mapping, Sequence
import os
from typing import Any

from ._turboxlsx import (
    ArrowTable,
    Reader,
    RowBatchIterator,
    SheetReader,
    SheetWriter,
    Writer,
    open as _open,
)

__all__ = [
    "ArrowTable",
    "Reader",
    "RowBatchIterator",
    "SheetReader",
    "SheetWriter",
    "Writer",
    "open",
    "read",
    "read_arrow",
    "write",
]

open = _open


def read(
    source: str | os.PathLike[str] | bytes | bytearray | memoryview,
    sheet: int | str | None = 0,
    *,
    header: bool = True,
    start_row: int = 0,
    end_row: int | None = None,
    columns: Sequence[int | str] | None = None,
    skip_empty: bool = False,
    as_columns: bool = False,
    dates: bool = True,
    fill_merged: bool = False,
) -> list[list[Any]] | dict[str, Any]:
    """Read a worksheet (or all sheets in parallel when ``sheet=None``) from an .xlsx file or bytes.

    - ``sheet=None``: reads all sheets in parallel and returns ``dict[sheet_name, ...]``.
    - ``as_columns=False`` (default): returns ``list[list[Any]]``.
    - ``as_columns=True``: returns ``dict[str, list[Any]]`` (uses first row as keys when ``header=True``).
    """
    with _open(source) as wb:
        if sheet is None:
            return wb.read_all(
                header=header,
                as_columns=as_columns,
                start_row=start_row,
                end_row=end_row,
                skip_empty=skip_empty,
                dates=dates,
                fill_merged=fill_merged,
            )
        cols_arg = list(columns) if columns is not None else None
        ws = wb[sheet]
        if as_columns:
            return ws.read_columns(
                header=header,
                start_row=start_row,
                end_row=end_row,
                columns=cols_arg,
                skip_empty=skip_empty,
                dates=dates,
                fill_merged=fill_merged,
            )
        return ws.read_rows(
            start_row=start_row,
            end_row=end_row,
            columns=cols_arg,
            skip_empty=skip_empty,
            dates=dates,
            fill_merged=fill_merged,
        )


def read_arrow(
    source: str | os.PathLike[str] | bytes | bytearray | memoryview,
    sheet: int | str = 0,
    *,
    header: bool = True,
    start_row: int = 0,
    end_row: int | None = None,
    columns: Sequence[int | str] | None = None,
    skip_empty: bool = False,
    dates: bool = True,
    fill_merged: bool = False,
) -> ArrowTable:
    """Zero-boxing columnar read returning an Arrow PyCapsule (`__arrow_c_stream__`) table.

    Directly consumable by `pyarrow.table(...)`, `polars.from_arrow(...)`, and DuckDB.
    """
    cols_arg = list(columns) if columns is not None else None
    with _open(source) as wb:
        return wb[sheet].read_arrow(
            header=header,
            start_row=start_row,
            end_row=end_row,
            columns=cols_arg,
            skip_empty=skip_empty,
            dates=dates,
            fill_merged=fill_merged,
        )


def _is_multi_sheet_mapping(data: Mapping[str, Any]) -> bool:
    if not data:
        return False
    first_val = next(iter(data.values()))
    if isinstance(first_val, Mapping) or hasattr(first_val, "__arrow_c_stream__"):
        return True
    if hasattr(first_val, "columns") and hasattr(first_val, "iloc"):
        return True
    if isinstance(first_val, (list, tuple)) and first_val and isinstance(first_val[0], (list, tuple)):
        return True
    return False


def _populate_sheet(
    wb: Writer,
    sheet_name: str,
    data: Any,
    headers: Sequence[str] | None,
    *,
    freeze_panes: tuple[int, int] | None = None,
    auto_filter: bool = False,
    col_widths: Sequence[float | None] | Mapping[int, float] | None = None,
) -> None:
    if isinstance(data, Mapping) or hasattr(data, "__arrow_c_stream__"):
        ws = wb.add_sheet(
            sheet_name,
            freeze_panes=freeze_panes,
            auto_filter=auto_filter,
            col_widths=col_widths,
        )
        ws.write_columns(data)
    elif hasattr(data, "columns") and hasattr(data, "iloc"):
        # Classic NumPy-backed Pandas DataFrame fallback
        ws = wb.add_sheet(
            sheet_name,
            freeze_panes=freeze_panes,
            auto_filter=auto_filter,
            col_widths=col_widths,
        )
        ws.write_columns({str(c): data[c].to_numpy() for c in data.columns})
    else:
        hdrs = list(headers) if headers is not None else None
        ws = wb.add_sheet(
            sheet_name,
            headers=hdrs,
            freeze_panes=freeze_panes,
            auto_filter=auto_filter,
            col_widths=col_widths,
        )
        ws.write_rows(data)


def write(
    target: str | os.PathLike[str] | None,
    data: Mapping[str, Any] | Iterable[Iterable[Any]],
    *,
    sheet: str = "Sheet1",
    headers: Sequence[str] | None = None,
    compression_level: int = 1,
    shared_strings: bool = False,
    native_dates: bool = False,
    nan_policy: str = "empty",
    freeze_panes: tuple[int, int] | None = None,
    auto_filter: bool = False,
    col_widths: Sequence[float | None] | Mapping[int, float] | None = None,
) -> bytes | None:
    """Write rows, column dict, or multi-sheet dict to an .xlsx file (or bytes if ``target=None``)."""
    wb = Writer(
        compression_level=compression_level,
        shared_strings=shared_strings,
        native_dates=native_dates,
        nan_policy=nan_policy,
    )
    if isinstance(data, Mapping) and _is_multi_sheet_mapping(data):
        for sheet_name, sheet_data in data.items():
            _populate_sheet(
                wb,
                str(sheet_name),
                sheet_data,
                None,
                freeze_panes=freeze_panes,
                auto_filter=auto_filter,
                col_widths=col_widths,
            )
    else:
        _populate_sheet(
            wb,
            sheet,
            data,
            headers,
            freeze_panes=freeze_panes,
            auto_filter=auto_filter,
            col_widths=col_widths,
        )

    if target is None:
        return wb.to_bytes()
    wb.save(target)
    return None
