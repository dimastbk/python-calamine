# Some documentations from upstream under MIT License. See authors in https://github.com/tafia/calamine
from __future__ import annotations

import datetime
import enum
import os
import types
import typing

@typing.type_check_only
class ReadBuffer(typing.Protocol):
    def seek(self, __offset: int, __whence: int = ...) -> int: ...
    def read(self, __size: int = ...) -> bytes | None: ...

@typing.final
class CellErrorType:
    Div0: typing.ClassVar[CellErrorType]
    NA: typing.ClassVar[CellErrorType]
    Name: typing.ClassVar[CellErrorType]
    Null: typing.ClassVar[CellErrorType]
    Num: typing.ClassVar[CellErrorType]
    Ref: typing.ClassVar[CellErrorType]
    Value: typing.ClassVar[CellErrorType]
    GettingData: typing.ClassVar[CellErrorType]
    Spill: typing.ClassVar[CellErrorType]
    Calc: typing.ClassVar[CellErrorType]
    Blocked: typing.ClassVar[CellErrorType]
    Unknown: typing.ClassVar[CellErrorType]
    Field: typing.ClassVar[CellErrorType]
    Connect: typing.ClassVar[CellErrorType]
    Busy: typing.ClassVar[CellErrorType]
    Python: typing.ClassVar[CellErrorType]
    Other: typing.ClassVar[CellErrorType]

@typing.final
class CellError:
    """A spreadsheet error returned when preserve_errors=True."""

    def __new__(cls, type: CellErrorType, value: str) -> CellError: ...
    @property
    def type(self) -> CellErrorType: ...
    @property
    def value(self) -> str: ...

_Cell = (
    int
    | float
    | str
    | bool
    | datetime.time
    | datetime.date
    | datetime.datetime
    | datetime.timedelta
)

_Rows = list[list[_Cell]]
_RowsWithErrors = list[list[_Cell | CellError]]
_RowsWithNone = list[list[_Cell | None]]
_RowsWithBoth = list[list[_Cell | CellError | None]]

@typing.final
class SheetTypeEnum(enum.Enum):
    WorkSheet = ...
    DialogSheet = ...
    MacroSheet = ...
    ChartSheet = ...
    Vba = ...

@typing.final
class SheetVisibleEnum(enum.Enum):
    Visible = ...
    """Visible."""
    Hidden = ...
    """Hidden."""
    VeryHidden = ...
    """The sheet is hidden and cannot be displayed using the user interface. It is supported only by Excel formats."""

@typing.final
class SheetMetadata:
    name: str
    """Name of sheet."""
    typ: SheetTypeEnum
    """Type of sheet.

    Only Excel formats support this. Default value for ODS is `WorkSheet`.
    """
    visible: SheetVisibleEnum
    """Visible of sheet."""

    def __new__(
        cls, name: str, typ: SheetTypeEnum, visible: SheetVisibleEnum
    ) -> SheetMetadata: ...

@typing.final
class Hyperlink:
    """A hyperlink declared in an XLSX worksheet."""

    @property
    def range(self) -> tuple[tuple[int, int], tuple[int, int]]:
        """Inclusive start and end as zero-based (row, column) pairs on the sheet."""

    @property
    def target(self) -> str | None:
        """External URL, email or file target. None for internal links."""

    @property
    def location(self) -> str | None:
        """Location within this workbook or the target file, if specified."""

    @property
    def displayed_text(self) -> str | None:
        """Optional display text in the hyperlink metadata. The cell value may differ."""

    @property
    def tooltip(self) -> str | None:
        """Optional text displayed when hovering over the link."""

@typing.final
class CalamineSheet:
    name: str
    @property
    def height(self) -> int:
        """Get the row height of a sheet data.

        The height is defined as the number of rows between the start and end positions.
        """

    @property
    def width(self) -> int:
        """Get the column width of a sheet data.

        The width is defined as the number of columns between the start and end positions.
        """

    @property
    def total_height(self) -> int: ...
    @property
    def total_width(self) -> int: ...
    @property
    def start(self) -> tuple[int, int] | None:
        """Get top left cell position of a sheet data."""

    @property
    def end(self) -> tuple[int, int] | None:
        """Get bottom right cell position of a sheet data."""

    @typing.overload
    def to_python(
        self,
        skip_empty_area: bool = True,
        nrows: int | None = None,
        *,
        preserve_errors: typing.Literal[False] = False,
        empty_as_none: typing.Literal[False] = False,
    ) -> _Rows:
        """Return rows, skipping leading empty rows and columns unless skip_empty_area=False."""
    # The two single-flag bool overloads overlap only when both flags are False.
    # Each method's first overload handles that case.
    @typing.overload
    def to_python(  # type: ignore[overload-overlap]
        self,
        skip_empty_area: bool = True,
        nrows: int | None = None,
        *,
        preserve_errors: bool,
        empty_as_none: typing.Literal[False] = False,
    ) -> _Rows | _RowsWithErrors: ...
    @typing.overload
    def to_python(
        self,
        skip_empty_area: bool = True,
        nrows: int | None = None,
        *,
        preserve_errors: typing.Literal[False] = False,
        empty_as_none: typing.Literal[True],
    ) -> _RowsWithNone: ...
    @typing.overload
    def to_python(
        self,
        skip_empty_area: bool = True,
        nrows: int | None = None,
        *,
        preserve_errors: typing.Literal[True],
        empty_as_none: typing.Literal[True],
    ) -> _RowsWithBoth: ...
    @typing.overload
    def to_python(
        self,
        skip_empty_area: bool = True,
        nrows: int | None = None,
        *,
        preserve_errors: typing.Literal[False] = False,
        empty_as_none: bool,
    ) -> _Rows | _RowsWithNone: ...
    @typing.overload
    def to_python(
        self,
        skip_empty_area: bool = True,
        nrows: int | None = None,
        *,
        preserve_errors: bool = False,
        empty_as_none: bool,
    ) -> _Rows | _RowsWithErrors | _RowsWithNone | _RowsWithBoth: ...
    @typing.overload
    def iter_rows(
        self,
        *,
        preserve_errors: typing.Literal[False] = False,
        empty_as_none: typing.Literal[False] = False,
    ) -> typing.Iterator[list[_Cell]]:
        """Iterate over worksheet rows."""

    @typing.overload
    def iter_rows(  # type: ignore[overload-overlap]
        self, *, preserve_errors: bool, empty_as_none: typing.Literal[False] = False
    ) -> typing.Iterator[list[_Cell]] | typing.Iterator[list[_Cell | CellError]]: ...
    @typing.overload
    def iter_rows(
        self,
        *,
        preserve_errors: typing.Literal[False] = False,
        empty_as_none: typing.Literal[True],
    ) -> typing.Iterator[list[_Cell | None]]: ...
    @typing.overload
    def iter_rows(
        self,
        *,
        preserve_errors: typing.Literal[True],
        empty_as_none: typing.Literal[True],
    ) -> typing.Iterator[list[_Cell | CellError | None]]: ...
    @typing.overload
    def iter_rows(
        self, *, preserve_errors: typing.Literal[False] = False, empty_as_none: bool
    ) -> typing.Iterator[list[_Cell] | list[_Cell | None]]: ...
    @typing.overload
    def iter_rows(
        self, *, preserve_errors: bool = False, empty_as_none: bool
    ) -> typing.Iterator[
        list[_Cell]
        | list[_Cell | CellError]
        | list[_Cell | None]
        | list[_Cell | CellError | None]
    ]: ...
    @property
    def merged_cell_ranges(
        self,
    ) -> list[tuple[tuple[int, int], tuple[int, int]]]:
        """Return a copy of merged cell ranges.

        Each range contains the start and end coordinates as zero-based
        (row, column) pairs. Returns an empty list if there are no merges.

        Raises:
            MergedCellsNotLoaded: If loading was disabled for XLSX, XLS or XLSB.
            MergedCellsNotSupported: If the workbook is ODS.
        """

    @property
    def hyperlinks(self) -> list[Hyperlink]:
        """Return a copy of the worksheet hyperlinks, excluding HYPERLINK formulas.

        Returns an empty list if the sheet contains no hyperlinks.

        Raises:
            HyperlinksNotLoaded: If load_hyperlinks was False for an XLSX sheet.
            HyperlinksNotSupported: If the workbook format is unsupported.
        """

@typing.final
class CalamineTable:
    name: str
    """Get the name of the table."""
    sheet: str
    """Get the name of the parent worksheet for a table."""
    columns: list[str]
    """Get the header names of the table columns.

    In Excel table headers can be hidden but the table will still have
    column header names.
    """
    @property
    def height(self) -> int:
        """Get the row height of a table data.

        The height is defined as the number of rows between the start and end positions.
        """

    @property
    def width(self) -> int:
        """Get the column width of a table data.

        The width is defined as the number of columns between the start and end positions.
        """

    @property
    def start(self) -> tuple[int, int] | None:
        """Get top left cell position of a table data."""

    @property
    def end(self) -> tuple[int, int] | None:
        """Get bottom right cell position of a table data."""

    @typing.overload
    def to_python(
        self,
        *,
        preserve_errors: typing.Literal[False] = False,
        empty_as_none: typing.Literal[False] = False,
    ) -> _Rows:
        """Return the table data as rows."""

    @typing.overload
    def to_python(  # type: ignore[overload-overlap]
        self, *, preserve_errors: bool, empty_as_none: typing.Literal[False] = False
    ) -> _Rows | _RowsWithErrors: ...
    @typing.overload
    def to_python(
        self,
        *,
        preserve_errors: typing.Literal[False] = False,
        empty_as_none: typing.Literal[True],
    ) -> _RowsWithNone: ...
    @typing.overload
    def to_python(
        self,
        *,
        preserve_errors: typing.Literal[True],
        empty_as_none: typing.Literal[True],
    ) -> _RowsWithBoth: ...
    @typing.overload
    def to_python(
        self, *, preserve_errors: typing.Literal[False] = False, empty_as_none: bool
    ) -> _Rows | _RowsWithNone: ...
    @typing.overload
    def to_python(
        self, *, preserve_errors: bool = False, empty_as_none: bool
    ) -> _Rows | _RowsWithErrors | _RowsWithNone | _RowsWithBoth: ...

@typing.final
class WorkbookProperties:
    """Document properties of a workbook.

    Fields that the file doesn't store are `None`. `created` and `modified` are
    timezone-aware when the file stores a UTC offset (xlsx, xlsb and xls always do)
    and naive otherwise, for example in ods files saved by LibreOffice. A date the
    file stores in another format is `None`.
    """

    creator: str | None
    """Creator (author) of the workbook."""
    last_modified_by: str | None
    """User who last saved the workbook."""
    created: datetime.datetime | None
    """Creation date."""
    modified: datetime.datetime | None
    """Last modification date."""
    title: str | None
    """Title."""
    subject: str | None
    """Subject."""
    description: str | None
    """Description or comments."""
    keywords: str | None
    """Keywords."""
    category: str | None
    """Category."""
    content_status: str | None
    """Content status."""
    revision: str | None
    """Revision number."""
    version: str | None
    """Version."""
    application: str | None
    """Name of the application that created the workbook."""
    app_version: str | None
    """Version of the application that created the workbook."""
    company: str | None
    """Company."""
    template: str | None
    """Template the workbook is based on."""
    manager: str | None
    """Manager."""
    custom_properties: dict[str, str]
    """Custom document properties, keyed by name.

    Values are returned as the text stored in the file, for example `"4"`,
    `"true"` or `"2020-08-24T20:19:22Z"`.
    """

@typing.final
class CalamineWorkbook:
    path: str | None
    """Path to file. `None` if bytes was loaded."""
    sheet_names: list[str]
    """All sheet names of this workbook, in workbook order."""
    sheets_metadata: list[SheetMetadata]
    """All sheets metadata of this workbook, in workbook order."""
    table_names: list[str] | None
    """All table names of this workbook."""
    @property
    def workbook_properties(self) -> WorkbookProperties:
        """Document properties of this workbook, such as the creator and title.

        Supported for xlsx, xlsb, xls and ods. The properties are read when this
        attribute is first accessed, not when the workbook is opened.

        Raises:
            WorkbookClosed: If workbook already closed.
        """

    @classmethod
    def from_object(
        cls, path_or_filelike: str | os.PathLike | ReadBuffer, load_tables: bool = False
    ) -> "CalamineWorkbook":
        """Determining type of pyobject and reading from it.

        Args:
            path_or_filelike (str | os.PathLike | ReadBuffer): path to file or IO (must implement read/seek methods).
            load_tables (bool): load Excel tables (supported for XLSX only).
        """

    @classmethod
    def from_path(
        cls, path: str | os.PathLike, load_tables: bool = False
    ) -> "CalamineWorkbook":
        """Reading file from path.

        Args:
            path (str | os.PathLike): path to file.
            load_tables (bool): load Excel tables (supported for XLSX only).
        """

    @classmethod
    def from_filelike(
        cls, filelike: ReadBuffer, load_tables: bool = False
    ) -> "CalamineWorkbook":
        """Reading file from IO.

        Args:
            filelike : IO (must implement read/seek methods).
            load_tables (bool): load Excel tables (supported for XLSX only).
        """

    def close(self) -> None:
        """Close the workbook.

        Drop internal rust structure from workbook (and close the file under the hood).
        `get_sheet_by_name`/`get_sheet_by_index` will raise WorkbookClosed after calling that method.

        Raises:
            WorkbookClosed: If workbook already closed.
        """

    def __enter__(self) -> "CalamineWorkbook": ...
    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc_val: BaseException | None,
        exc_tb: types.TracebackType | None,
    ) -> None: ...
    def get_sheet_by_name(
        self,
        name: str,
        *,
        load_merged_cells: bool = True,
        load_hyperlinks: bool = False,
        max_cells: int | None = None,
    ) -> CalamineSheet:
        """Get worksheet by name.

        Args:
            name (str): name of worksheet.
            load_merged_cells (bool): Set to False to skip merged cell ranges.
                Omitting this argument emits a DeprecationWarning. The default
                will change from True to False in a future release.
            load_hyperlinks (bool): Load XLSX worksheet hyperlinks.
            max_cells (int | None): Stop reading an XLSX worksheet if the grid from
                the first to the last used cell would hold more than this many cells,
                or if the file stores more non-empty cells than this.

        Returns:
            CalamineSheet

        Raises:
            WorkbookClosed: If workbook already closed.
            WorksheetNotFound: If worksheet not found in workbook.
            MergedCellsNotSupported: If load_merged_cells=True was explicitly
                requested for an ODS workbook.
            HyperlinksNotSupported: If load_hyperlinks=True for a non-XLSX workbook.
            CellLimitExceeded: If the worksheet exceeds max_cells.
            CellLimitNotSupported: If max_cells is set for a non-XLSX workbook.
        """

    def get_sheet_by_index(
        self,
        index: int,
        *,
        load_merged_cells: bool = True,
        load_hyperlinks: bool = False,
        max_cells: int | None = None,
    ) -> CalamineSheet:
        """Get worksheet by index.

        Args:
            index (int): index of worksheet.
            load_merged_cells (bool): Set to False to skip merged cell ranges.
                Omitting this argument emits a DeprecationWarning. The default
                will change from True to False in a future release.
            load_hyperlinks (bool): Load XLSX worksheet hyperlinks.
            max_cells (int | None): Stop reading an XLSX worksheet if the grid from
                the first to the last used cell would hold more than this many cells,
                or if the file stores more non-empty cells than this.

        Returns:
            CalamineSheet

        Raises:
            WorkbookClosed: If workbook already closed.
            WorksheetNotFound: If worksheet not found in workbook.
            MergedCellsNotSupported: If load_merged_cells=True was explicitly
                requested for an ODS workbook.
            HyperlinksNotSupported: If load_hyperlinks=True for a non-XLSX workbook.
            CellLimitExceeded: If the worksheet exceeds max_cells.
            CellLimitNotSupported: If max_cells is set for a non-XLSX workbook.
        """

    def get_table_by_name(self, name: str) -> CalamineTable:
        """Get table by name.

        Args:
            name(str): name of table

        Returns:
            CalamineTable

        Raises:
            WorkbookClosed: If workbook already closed.
            TableNotFound: If table not found in workbook.
        """

class CalamineError(Exception): ...
class CellLimitExceeded(CalamineError): ...
class CellLimitNotSupported(CalamineError): ...
class HyperlinksNotLoaded(CalamineError): ...
class HyperlinksNotSupported(CalamineError): ...
class MergedCellsNotLoaded(CalamineError): ...
class MergedCellsNotSupported(CalamineError): ...
class PasswordError(CalamineError): ...
class WorksheetNotFound(CalamineError): ...
class XmlError(CalamineError): ...
class ZipError(CalamineError): ...
class WorkbookClosed(CalamineError): ...
class TablesNotLoaded(CalamineError): ...
class TablesNotSupported(CalamineError): ...
class TableNotFound(CalamineError): ...

def load_workbook(
    path_or_filelike: str | os.PathLike | ReadBuffer, load_tables: bool = False
) -> CalamineWorkbook:
    """Determining type of pyobject and reading from it.

    Args:
        path_or_filelike (str | os.PathLike | ReadBuffer): path to file or IO (must implement read/seek methods).
        load_tables (bool): load Excel tables (supported for XLSX only).
    """

__all__ = [
    "CalamineError",
    "CalamineSheet",
    "CalamineTable",
    "CalamineWorkbook",
    "CellError",
    "CellErrorType",
    "CellLimitExceeded",
    "CellLimitNotSupported",
    "Hyperlink",
    "HyperlinksNotLoaded",
    "HyperlinksNotSupported",
    "MergedCellsNotLoaded",
    "MergedCellsNotSupported",
    "PasswordError",
    "SheetMetadata",
    "SheetTypeEnum",
    "SheetVisibleEnum",
    "TableNotFound",
    "TablesNotLoaded",
    "TablesNotSupported",
    "WorkbookClosed",
    "WorkbookProperties",
    "WorksheetNotFound",
    "XmlError",
    "ZipError",
    "load_workbook",
]
