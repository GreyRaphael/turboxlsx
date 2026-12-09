from collections.abc import Iterable, Iterator, Mapping, Sequence
import os
from typing import Any, Literal, overload

PathLike = str | os.PathLike[str]
BytesLike = bytes | bytearray | memoryview
Source = PathLike | BytesLike
NanPolicy = Literal["empty", "error"]

class ArrowTable:
    @property
    def num_rows(self) -> int: ...
    @property
    def num_columns(self) -> int: ...
    @property
    def column_names(self) -> list[str]: ...
    def __arrow_c_schema__(self) -> Any: ...
    def __arrow_c_stream__(self, requested_schema: Any = None) -> Any: ...

class RowBatchIterator(Iterator[list[list[Any]]]):
    def close(self) -> None: ...
    def __iter__(self) -> RowBatchIterator: ...
    def __next__(self) -> list[list[Any]]: ...

ColSpec = Sequence[int | str]

class SheetReader:
    @property
    def name(self) -> str: ...
    @property
    def shape(self) -> tuple[int, int] | None: ...
    @property
    def merged_cells(self) -> list[tuple[int, int, int, int]]: ...
    @property
    def headers(self) -> list[Any]: ...
    def read_rows(
        self,
        *,
        start_row: int = 0,
        end_row: int | None = None,
        columns: ColSpec | None = None,
        skip_empty: bool = False,
        dates: bool = True,
        fill_merged: bool = False,
    ) -> list[list[Any]]: ...
    def read_columns(
        self,
        *,
        header: bool = True,
        start_row: int = 0,
        end_row: int | None = None,
        columns: ColSpec | None = None,
        skip_empty: bool = False,
        dates: bool = True,
        fill_merged: bool = False,
    ) -> dict[str, list[Any]]: ...
    def read_arrow(
        self,
        *,
        header: bool = True,
        start_row: int = 0,
        end_row: int | None = None,
        columns: ColSpec | None = None,
        skip_empty: bool = False,
        dates: bool = True,
        fill_merged: bool = False,
    ) -> ArrowTable: ...
    def iter_rows(
        self,
        *,
        batch_size: int = 4096,
        start_row: int = 0,
        end_row: int | None = None,
        columns: ColSpec | None = None,
        skip_empty: bool = False,
        dates: bool = True,
    ) -> RowBatchIterator: ...

class Reader:
    def __init__(self, source: Source) -> None: ...
    @property
    def sheet_names(self) -> list[str]: ...
    @property
    def sheet_states(self) -> dict[str, str]: ...
    @property
    def defined_names(self) -> dict[str, str]: ...
    def __len__(self) -> int: ...
    def __getitem__(self, key: int | str) -> SheetReader: ...
    def sheet(self, key: int | str) -> SheetReader: ...
    def read_all(
        self,
        *,
        sheets: Sequence[int | str] | None = None,
        header: bool = True,
        as_columns: bool = False,
        start_row: int = 0,
        end_row: int | None = None,
        skip_empty: bool = False,
        dates: bool = True,
        fill_merged: bool = False,
    ) -> dict[str, Any]: ...
    def close(self) -> None: ...
    def __enter__(self) -> Reader: ...
    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> bool: ...

class SheetWriter:
    def add_column(self, data: Any, name: str | None = None) -> None: ...
    def write_columns(self, columns: Mapping[str, Any] | Iterable[Any]) -> None: ...
    def write_rows(self, rows: Iterable[Iterable[Any]]) -> None: ...

ColWidths = Sequence[float | None] | Mapping[int, float]

class Writer:
    def __init__(
        self,
        path: PathLike | None = None,
        *,
        compression_level: int = 1,
        shared_strings: bool = False,
        native_dates: bool = False,
        nan_policy: NanPolicy = "empty",
    ) -> None: ...
    def add_sheet(
        self,
        name: str,
        headers: Sequence[str] | None = None,
        *,
        freeze_panes: tuple[int, int] | None = None,
        auto_filter: bool = False,
        col_widths: ColWidths | None = None,
        hidden: bool = False,
        tab_color: str | None = None,
    ) -> SheetWriter: ...
    def save(self, path: PathLike | None = None) -> None: ...
    def to_bytes(self) -> bytes: ...
    def __enter__(self) -> Writer: ...
    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> bool: ...

def open(source: Source) -> Reader: ...

@overload
def read(
    source: Source,
    sheet: None,
    *,
    header: bool = True,
    start_row: int = 0,
    end_row: int | None = None,
    columns: ColSpec | None = None,
    skip_empty: bool = False,
    as_columns: bool = False,
    dates: bool = True,
    fill_merged: bool = False,
) -> dict[str, Any]: ...

@overload
def read(
    source: Source,
    sheet: int | str = 0,
    *,
    header: bool = True,
    start_row: int = 0,
    end_row: int | None = None,
    columns: ColSpec | None = None,
    skip_empty: bool = False,
    as_columns: Literal[False] = False,
    dates: bool = True,
    fill_merged: bool = False,
) -> list[list[Any]]: ...

@overload
def read(
    source: Source,
    sheet: int | str = 0,
    *,
    header: bool = True,
    start_row: int = 0,
    end_row: int | None = None,
    columns: ColSpec | None = None,
    skip_empty: bool = False,
    as_columns: Literal[True],
    dates: bool = True,
    fill_merged: bool = False,
) -> dict[str, list[Any]]: ...

def read_arrow(
    source: Source,
    sheet: int | str = 0,
    *,
    header: bool = True,
    start_row: int = 0,
    end_row: int | None = None,
    columns: ColSpec | None = None,
    skip_empty: bool = False,
    dates: bool = True,
    fill_merged: bool = False,
) -> ArrowTable: ...

@overload
def write(
    target: PathLike,
    data: Any,
    *,
    sheet: str = "Sheet1",
    headers: Sequence[str] | None = None,
    compression_level: int = 1,
    shared_strings: bool = False,
    native_dates: bool = False,
    nan_policy: NanPolicy = "empty",
    freeze_panes: tuple[int, int] | None = None,
    auto_filter: bool = False,
    col_widths: ColWidths | None = None,
) -> None: ...

@overload
def write(
    target: None,
    data: Any,
    *,
    sheet: str = "Sheet1",
    headers: Sequence[str] | None = None,
    compression_level: int = 1,
    shared_strings: bool = False,
    native_dates: bool = False,
    nan_policy: NanPolicy = "empty",
    freeze_panes: tuple[int, int] | None = None,
    auto_filter: bool = False,
    col_widths: ColWidths | None = None,
) -> bytes: ...
