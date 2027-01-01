import os
import subprocess
import sys
from datetime import date, datetime, time, timedelta
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from python_calamine import (
    CalamineError,
    CalamineWorkbook,
    CellError,
    CellErrorType,
    CellLimitExceeded,
    CellLimitNotSupported,
    MergedCellsNotLoaded,
    MergedCellsNotSupported,
    PasswordError,
    WorkbookClosed,
    WorksheetNotFound,
    ZipError,
)

PATH = Path(__file__).parent / "data"


def test_ods_read():
    names = ["Sheet1", "Sheet2", "Merged Cells"]
    data = [
        ["", "", "", "", "", "", "", "", "", ""],
        [
            "String",
            1.0,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            time(10, 10, 10, 100000),
            # duration (255:10:10) isn't supported
            # see https://github.com/tafia/calamine/pull/288 and https://github.com/chronotope/chrono/issues/579
            "PT255H10M10S",
        ],
    ]

    reader = CalamineWorkbook.from_object(PATH / "base.ods")

    assert names == reader.sheet_names
    assert data == reader.get_sheet_by_name("Sheet1").to_python(skip_empty_area=False)

    data_skipped = [
        [
            "String",
            1.0,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            time(10, 10, 10, 100000),
            # duration (255:10:10) isn't supported
            # see https://github.com/tafia/calamine/pull/288 and https://github.com/chronotope/chrono/issues/579
            "PT255H10M10S",
        ],
    ]
    assert data_skipped == reader.get_sheet_by_index(0).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python(skip_empty_area=False)


@pytest.mark.parametrize(
    "method, key", [("get_sheet_by_name", "Sheet1"), ("get_sheet_by_index", 0)]
)
def test_ods_merged_cells_not_supported(method, key, recwarn):
    reader = CalamineWorkbook.from_path(PATH / "base.ods")
    get_sheet = getattr(reader, method)
    with pytest.warns(DeprecationWarning, match="load_merged_cells"):
        default = get_sheet(key)
    skipped = get_sheet(key, load_merged_cells=False)
    assert skipped.to_python() == default.to_python()

    with pytest.raises(MergedCellsNotSupported, match="ODS"):
        get_sheet(key, load_merged_cells=True)
    for sheet in (default, skipped):
        with pytest.raises(MergedCellsNotSupported, match="ODS"):
            sheet.merged_cell_ranges
    assert not recwarn


def test_merged_cell_errors():
    assert issubclass(MergedCellsNotLoaded, CalamineError)
    assert issubclass(MergedCellsNotSupported, CalamineError)


def test_xls_read():
    names = ["Sheet1", "Sheet2", "Merged Cells"]
    data = [
        ["", "", "", "", "", "", "", "", "", ""],
        [
            "String",
            1,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            timedelta(hours=10, minutes=10, seconds=10, microseconds=100000),
            timedelta(hours=255, minutes=10, seconds=10),
        ],
    ]

    reader = CalamineWorkbook.from_object(PATH / "base.xls")

    assert names == reader.sheet_names
    assert data == reader.get_sheet_by_index(0).to_python(skip_empty_area=False)

    data_skipped = [
        [
            "String",
            1,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            timedelta(hours=10, minutes=10, seconds=10, microseconds=100000),
            timedelta(hours=255, minutes=10, seconds=10),
        ],
    ]
    assert data_skipped == reader.get_sheet_by_index(0).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python(skip_empty_area=False)

    assert [((0, 0), (1, 0)), ((0, 1), (1, 1))] == reader.get_sheet_by_name(
        "Merged Cells"
    ).merged_cell_ranges


def test_xlsb_read():
    names = ["Sheet1", "Sheet2", "Sheet3", "Merged Cells"]
    data = [
        ["", "", "", "", "", "", "", "", "", ""],
        [
            "String",
            1,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            timedelta(hours=10, minutes=10, seconds=10, microseconds=100000),
            timedelta(hours=255, minutes=10, seconds=10),
        ],
    ]

    reader = CalamineWorkbook.from_object(PATH / "base.xlsb")

    assert names == reader.sheet_names
    assert data == reader.get_sheet_by_index(0).to_python(skip_empty_area=False)

    data_skipped = [
        [
            "String",
            1,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            timedelta(hours=10, minutes=10, seconds=10, microseconds=100000),
            timedelta(hours=255, minutes=10, seconds=10),
        ],
    ]
    assert data_skipped == reader.get_sheet_by_index(0).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python(skip_empty_area=False)

    assert reader.get_sheet_by_name("Merged Cells").merged_cell_ranges == [
        ((0, 0), (1, 0)),
        ((0, 1), (1, 1)),
    ]
    assert reader.get_sheet_by_name("Sheet1").merged_cell_ranges == []


def test_xlsb_merged_cells_filelike():
    reader = CalamineWorkbook.from_filelike(BytesIO((PATH / "base.xlsb").read_bytes()))
    assert reader.get_sheet_by_index(3).merged_cell_ranges == [
        ((0, 0), (1, 0)),
        ((0, 1), (1, 1)),
    ]


def test_xlsx_read():
    names = ["Sheet1", "Sheet2", "Sheet3", "Merged Cells"]
    data = [
        ["", "", "", "", "", "", "", "", "", ""],
        [
            "String",
            1,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            timedelta(hours=10, minutes=10, seconds=10, microseconds=100000),
            timedelta(hours=255, minutes=10, seconds=10),
        ],
    ]

    reader = CalamineWorkbook.from_object(PATH / "base.xlsx")

    assert names == reader.sheet_names
    assert data == reader.get_sheet_by_index(0).to_python(skip_empty_area=False)

    data_skipped = [
        [
            "String",
            1,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            timedelta(hours=10, minutes=10, seconds=10, microseconds=100000),
            timedelta(hours=255, minutes=10, seconds=10),
        ],
    ]
    assert data_skipped == reader.get_sheet_by_index(0).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python()
    assert [] == reader.get_sheet_by_index(1).to_python(skip_empty_area=False)

    assert [((0, 0), (1, 0)), ((0, 1), (1, 1))] == reader.get_sheet_by_name(
        "Merged Cells"
    ).merged_cell_ranges


@pytest.mark.parametrize(
    "method, key", [("get_sheet_by_name", "Merged Cells"), ("get_sheet_by_index", 3)]
)
def test_load_merged_cells_deprecated_default(method, key, recwarn):
    reader = CalamineWorkbook.from_path(PATH / "base.xlsx")
    get_sheet = getattr(reader, method)
    sheet = get_sheet(key)
    warning = recwarn.pop(DeprecationWarning)
    assert "load_merged_cells=True" in str(warning.message)
    assert "False" in str(warning.message)
    assert warning.filename == __file__

    explicit = get_sheet(key, load_merged_cells=True)
    assert sheet.merged_cell_ranges == explicit.merged_cell_ranges
    skipped = get_sheet(key, load_merged_cells=False)
    with pytest.raises(MergedCellsNotLoaded, match="load_merged_cells=True"):
        skipped.merged_cell_ranges
    with pytest.raises(TypeError):
        get_sheet(key, load_merged_cells=None)
    assert not recwarn


@pytest.mark.parametrize("filename", ["base.xlsx", "base.xls", "base.xlsb"])
def test_load_merged_cells(filename):
    reader = CalamineWorkbook.from_path(PATH / filename)
    index = reader.sheet_names.index("Merged Cells")
    by_name = reader.get_sheet_by_name("Merged Cells", load_merged_cells=False)
    by_index = reader.get_sheet_by_index(index, load_merged_cells=False)
    for sheet in (by_name, by_index):
        with pytest.raises(MergedCellsNotLoaded):
            sheet.merged_cell_ranges

    sheet = reader.get_sheet_by_index(index, load_merged_cells=True)
    assert sheet.merged_cell_ranges == [((0, 0), (1, 0)), ((0, 1), (1, 1))]
    empty = reader.get_sheet_by_name("Sheet1", load_merged_cells=True)
    assert empty.merged_cell_ranges == []


def test_xlsx_skip_invalid_merged_cells():
    buffer = BytesIO()
    with ZipFile(PATH / "base.xlsx") as src, ZipFile(buffer, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(
                    b"</sheetData>",
                    b'</sheetData><mergeCells><mergeCell ref="A1:A2:A3"/></mergeCells>',
                )
            dst.writestr(name, data)
    buffer.seek(0)
    reader = CalamineWorkbook.from_filelike(buffer)
    with pytest.raises(CalamineError):
        reader.get_sheet_by_name("Sheet1", load_merged_cells=True)

    sheet = reader.get_sheet_by_name("Sheet1", load_merged_cells=False)
    original = CalamineWorkbook.from_path(PATH / "base.xlsx")
    expected = original.get_sheet_by_index(0, load_merged_cells=True)
    assert sheet.to_python() == expected.to_python()


def test_xlsx_iter_rows():
    names = ["Sheet1", "Sheet2", "Sheet3", "Merged Cells"]
    data = [
        ["", "", "", "", "", "", "", "", "", ""],
        [
            "String",
            1,
            1.1,
            True,
            False,
            date(2010, 10, 10),
            datetime(2010, 10, 10, 10, 10, 10),
            time(10, 10, 10),
            timedelta(hours=10, minutes=10, seconds=10, microseconds=100000),
            timedelta(hours=255, minutes=10, seconds=10),
        ],
    ]

    reader = CalamineWorkbook.from_object(PATH / "base.xlsx")

    assert names == reader.sheet_names
    assert data == list(reader.get_sheet_by_index(0).iter_rows())


@pytest.mark.parametrize("filename", ["base.xlsx", "base.xls", "base.xlsb", "base.ods"])
def test_iter_rows_empty_sheet(filename):
    reader = CalamineWorkbook.from_object(PATH / filename)
    sheet = reader.get_sheet_by_index(1)

    assert sheet.start is None
    assert sheet.end is None
    assert sheet.to_python(empty_as_none=True) == []
    assert list(sheet.iter_rows(empty_as_none=True)) == []
    rows = sheet.iter_rows()

    assert list(rows) == []
    for _ in range(3):
        with pytest.raises(StopIteration):
            next(rows)

    sentinel = object()
    assert next(rows, sentinel) is sentinel


def test_nrows():
    reader = CalamineWorkbook.from_object(PATH / "base.xlsx")
    sheet = reader.get_sheet_by_name("Sheet3")

    assert sheet.to_python(nrows=1) == [
        ["line1", "line1", "line1"],
    ]

    assert sheet.to_python(nrows=2) == [
        ["line1", "line1", "line1"],
        ["line2", "line2", "line2"],
    ]

    assert sheet.to_python(nrows=4) == [
        ["line1", "line1", "line1"],
        ["line2", "line2", "line2"],
        ["line3", "line3", "line3"],
    ]

    assert sheet.to_python(skip_empty_area=False, nrows=2) == [
        ["", "", "", ""],
        ["", "line1", "line1", "line1"],
    ]

    assert sheet.to_python(skip_empty_area=False, nrows=5) == [
        ["", "", "", ""],
        ["", "line1", "line1", "line1"],
        ["", "line2", "line2", "line2"],
        ["", "line3", "line3", "line3"],
    ]

    assert sheet.to_python() == [
        ["line1", "line1", "line1"],
        ["line2", "line2", "line2"],
        ["line3", "line3", "line3"],
    ]


def test_nrows_zero():
    reader = CalamineWorkbook.from_object(PATH / "base.xlsx")
    sheet = reader.get_sheet_by_name("Sheet3")

    assert sheet.to_python(nrows=0) == []
    assert sheet.to_python(skip_empty_area=False, nrows=0) == []


@pytest.mark.parametrize(
    "path",
    [
        PATH / "base.xlsx",
        PATH / "base.xls",
        PATH / "base.xlsb",
        PATH / "base.ods",
    ],
)
def test_worksheet_errors(path):
    reader = CalamineWorkbook.from_object(path)
    with pytest.raises(WorksheetNotFound):
        reader.get_sheet_by_name("Sheet4")


@pytest.mark.parametrize(
    "path",
    [
        PATH / "password.xlsx",
        PATH / "password.xls",
        PATH / "password.xlsb",
        PATH / "password.ods",
    ],
)
def test_password_errors(path):
    with pytest.raises(PasswordError):
        CalamineWorkbook.from_object(path)


@pytest.mark.parametrize(
    "path",
    [
        PATH / "empty_file.xlsx",
        PATH / "empty_file.xlsb",
        PATH / "empty_file.ods",
    ],
)
def test_zip_errors(path):
    with pytest.raises(ZipError):
        CalamineWorkbook.from_path(path)


@pytest.mark.parametrize(
    "path",
    [
        PATH / "non_existent_file.xlsx",
        PATH / "non_existent_file.xls",
        PATH / "non_existent_file.xlsb",
        PATH / "non_existent_file.ods",
    ],
)
def test_io_errors(path):
    with pytest.raises(IOError):
        CalamineWorkbook.from_path(path)


@pytest.mark.parametrize(
    "path",
    [
        PATH / "base.xlsx",
        (PATH / "base.xlsx").as_posix(),
    ],
)
def test_path(path):
    CalamineWorkbook.from_path(path)


def test_path_error():
    with pytest.raises(TypeError):
        CalamineWorkbook.from_path(object())


def test_path_not_utf8(tmp_path):
    # File names on Linux can be any bytes; Python keeps invalid UTF-8 as
    # surrogate escapes (os.fsdecode), and the file must still open.
    data = (PATH / "base.xlsx").read_bytes()
    try:
        path = tmp_path / os.fsdecode(b"base\xff.xlsx")
        path.write_bytes(data)
    except (OSError, UnicodeError):
        pytest.skip("the file system does not allow non-UTF-8 file names")

    sheet_names = CalamineWorkbook.from_path(PATH / "base.xlsx").sheet_names
    for obj in (path, str(path)):
        assert CalamineWorkbook.from_path(obj).sheet_names == sheet_names
        assert CalamineWorkbook.from_object(obj).sheet_names == sheet_names


@pytest.mark.parametrize(
    "obj",
    [
        open(PATH / "base.xlsx", "rb"),
        BytesIO(open(PATH / "base.xlsx", "rb").read()),
    ],
)
def test_filelike(obj):
    CalamineWorkbook.from_filelike(obj)


@pytest.mark.parametrize(
    "obj",
    [
        PATH / "base.xlsx",
        (PATH / "base.xlsx").as_posix(),
        open(PATH / "base.xlsx", "rb"),
        BytesIO(open(PATH / "base.xlsx", "rb").read()),
    ],
)
def test_path_or_filelike(obj):
    CalamineWorkbook.from_object(obj)


def test_path_or_filelike_error():
    with pytest.raises(TypeError):
        CalamineWorkbook.from_object(object())


def test_close_workbook():
    reader = CalamineWorkbook.from_path(PATH / "base.xlsx")
    reader.close()

    with pytest.raises(WorkbookClosed):
        reader.get_sheet_by_index(1)


def test_close_workbook_double():
    reader = CalamineWorkbook.from_path(PATH / "base.xlsx")
    reader.close()

    with pytest.raises(WorkbookClosed):
        reader.close()


def test_context_manager_preserves_error_after_close():
    with pytest.raises(ValueError, match="original"):
        with CalamineWorkbook.from_path(PATH / "base.xlsx") as reader:
            reader.close()
            raise ValueError("original")


def test_datetime_overflow():
    reader = CalamineWorkbook.from_path(PATH / "issue139.xlsx")

    # 2994626.0 = 10099-01-01
    assert reader.get_sheet_by_index(0).to_python() == [["date"], [2994626.0]]


def test_xlsx_cell_errors():
    reader = CalamineWorkbook.from_path(PATH / "errors.xlsx")
    sheet = reader.get_sheet_by_name("Feuil1")
    expected = [
        [CellError(type=CellErrorType.Div0, value="#DIV/0!")],
        [CellError(CellErrorType.Name, "#NAME?")],
        [CellError(CellErrorType.Value, "#VALUE!")],
        [CellError(CellErrorType.Null, "#NULL!")],
        [CellError(CellErrorType.Ref, "#REF!")],
        [CellError(CellErrorType.Num, "#NUM!")],
        [CellError(CellErrorType.NA, "#N/A")],
    ]
    assert sheet.to_python() == list(sheet.iter_rows()) == [[""]] * len(expected)
    assert sheet.to_python(preserve_errors=True) == expected
    assert list(sheet.iter_rows(preserve_errors=True)) == expected


def test_xlsx_new_cell_errors():
    reader = CalamineWorkbook.from_path(PATH / "new_error_values.xlsx")
    sheet = reader.get_sheet_by_name("Cached")
    assert sheet.to_python()[1] == ["#SPILL!", ""]
    assert sheet.to_python(preserve_errors=True)[1:] == [
        ["#SPILL!", CellError(CellErrorType.Spill, "#SPILL!")],
        ["#CALC!", CellError(CellErrorType.Calc, "#CALC!")],
        ["#FIELD!", CellError(CellErrorType.Field, "#FIELD!")],
        ["#BLOCKED!", CellError(CellErrorType.Blocked, "#BLOCKED!")],
        ["#CONNECT!", CellError(CellErrorType.Connect, "#CONNECT!")],
        ["#BUSY!", CellError(CellErrorType.Busy, "#BUSY!")],
        ["#UNKNOWN!", CellError(CellErrorType.Unknown, "#UNKNOWN!")],
        ["#PYTHON!", CellError(CellErrorType.Python, "#PYTHON!")],
        ["#GETTING_DATA", CellError(CellErrorType.GettingData, "#DATA!")],
    ]

    sheet = reader.get_sheet_by_name("Excel")
    assert sheet.to_python(preserve_errors=True)[2] == [
        "#CALC!",
        CellError(CellErrorType.Value, "#VALUE!"),
        "",
    ]


def test_xlsb_formula_errors():
    reader = CalamineWorkbook.from_path(PATH / "formula_error_values.xlsb")
    sheet = reader.get_sheet_by_index(0)
    assert sheet.to_python()[0] == ["=NA()", ""]
    assert next(sheet.iter_rows(preserve_errors=True)) == [
        "=NA()",
        CellError(CellErrorType.NA, "#N/A"),
    ]


def test_ods_cell_errors():
    reader = CalamineWorkbook.from_path(PATH / "ods_error_values_de.ods")
    sheet = reader.get_sheet_by_index(0)
    assert sheet.to_python() == list(sheet.iter_rows()) == [[""]] * 7
    rows = sheet.to_python(preserve_errors=True)
    assert rows == list(sheet.iter_rows(preserve_errors=True))
    assert rows[0] == [CellError(CellErrorType.Div0, "#DIV/0!")]
    error = rows[1][0]
    assert error.type == CellErrorType.Other
    assert str(error) == error.value == "#NV"
    assert rows[3] == [CellError(CellErrorType.Other, "Fehler:509")]


def test_xls_empty_formula_and_missing_cell():
    sheet = CalamineWorkbook.from_path(PATH / "empty-formula.xls").get_sheet_by_index(0)
    assert sheet.to_python() == list(sheet.iter_rows()) == [["", "x"], ["", "x"]]
    expected = [["", "x"], [None, "x"]]
    assert sheet.to_python(empty_as_none=True) == expected
    assert list(sheet.iter_rows(empty_as_none=True)) == expected


def test_empty_as_none_padding():
    sheet = CalamineWorkbook.from_path(PATH / "base.xlsx").get_sheet_by_name("Sheet3")
    assert sheet.to_python(False, 2, empty_as_none=True) == [
        [None] * 4,
        [None, "line1", "line1", "line1"],
    ]
    assert sheet.to_python(nrows=1, empty_as_none=True) == [["line1"] * 3]
    rows = sheet.iter_rows(empty_as_none=True)
    assert next(rows) == [None] * 3
    assert next(rows) == ["line1"] * 3


@pytest.mark.parametrize(
    "options, expected",
    [
        ({}, ["", "", ""]),
        ({"empty_as_none": True}, [None, "", ""]),
        ({"preserve_errors": True}, ["", "", CellError(CellErrorType.Div0, "#DIV/0!")]),
        (
            {"preserve_errors": True, "empty_as_none": True},
            [None, "", CellError(CellErrorType.Div0, "#DIV/0!")],
        ),
    ],
)
def test_xlsx_blanks_strings_and_errors(options, expected):
    buffer = BytesIO()
    with ZipFile(PATH / "table-multiple.xlsx") as src, ZipFile(buffer, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b'<c r="A2"><v>1</v></c>', b"")
                data = data.replace(
                    b'<c r="B2" t="s"><v>2</v></c>',
                    b'<c r="B2" t="str"><f>""</f><v></v></c>',
                )
                data = data.replace(
                    b'<c r="C2"><v>50</v>', b'<c r="C2" t="e"><v>#DIV/0!</v>'
                )
            dst.writestr(name, data)
    buffer.seek(0)
    reader = CalamineWorkbook.from_filelike(buffer, load_tables=True)
    sheet = reader.get_sheet_by_name("Sheet1")
    table = reader.get_table_by_name("Inventory")
    assert sheet.to_python(**options)[1] == expected
    assert list(sheet.iter_rows(**options))[1] == expected
    assert table.to_python(**options)[0] == expected


def make_xlsx(sheet_data, dimension=b""):
    buffer = BytesIO()
    with ZipFile(PATH / "base.xlsx") as src, ZipFile(buffer, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = (
                    b'<worksheet xmlns="http://schemas.openxmlformats.org/'
                    b'spreadsheetml/2006/main">'
                    + dimension
                    + b"<sheetData>"
                    + sheet_data
                    + b"</sheetData></worksheet>"
                )
            dst.writestr(name, data)
    buffer.seek(0)
    return buffer


# B2:D3 is a grid of 6 cells with 3 of them used
GRID = (
    b'<row r="2"><c r="B2"><v>1</v></c><c r="D2"><v>2</v></c></row>'
    b'<row r="3"><c r="C3"><v>3</v></c></row>'
)
FAR_CELLS = (
    b'<row r="1"><c r="A1"><v>1</v></c></row>'
    b'<row r="40000"><c r="CV40000"><v>2</v></c></row>'
)


@pytest.mark.parametrize(
    "method, key", [("get_sheet_by_name", "Sheet1"), ("get_sheet_by_index", 0)]
)
@pytest.mark.parametrize("filelike", [True, False])
def test_max_cells(method, key, filelike, tmp_path):
    buffer = make_xlsx(GRID)
    if filelike:
        reader = CalamineWorkbook.from_filelike(buffer)
    else:
        path = tmp_path / "grid.xlsx"
        path.write_bytes(buffer.getvalue())
        reader = CalamineWorkbook.from_path(path)
    get_sheet = getattr(reader, method)

    for options in ({}, {"max_cells": None}, {"max_cells": 6}, {"max_cells": 7}):
        sheet = get_sheet(key, load_merged_cells=False, **options)
        assert (sheet.start, sheet.end) == ((1, 1), (2, 3))
        assert sheet.to_python() == [[1.0, "", 2.0], ["", 3.0, ""]]
    for max_cells in (5, 0):
        with pytest.raises(CellLimitExceeded, match=f"max_cells={max_cells}"):
            get_sheet(key, load_merged_cells=False, max_cells=max_cells)
    with pytest.raises(OverflowError):
        get_sheet(key, load_merged_cells=False, max_cells=-1)


@pytest.mark.parametrize(
    "filename",
    [
        "any_sheets.xlsx",
        "base.xlsx",
        "errors.xlsx",
        "issue139.xlsx",
        "new_error_values.xlsx",
        "table-multiple.xlsx",
    ],
)
def test_max_cells_same_grid(filename):
    reader = CalamineWorkbook.from_path(PATH / filename)
    options = {"preserve_errors": True, "empty_as_none": True}
    for name in reader.sheet_names:
        sheet = reader.get_sheet_by_name(name, load_merged_cells=False)
        size = sheet.height * sheet.width
        limited = reader.get_sheet_by_name(
            name, load_merged_cells=False, max_cells=size
        )
        assert (limited.start, limited.end) == (sheet.start, sheet.end)
        assert limited.to_python(**options) == sheet.to_python(**options)
        if size:
            with pytest.raises(CellLimitExceeded):
                reader.get_sheet_by_name(
                    name, load_merged_cells=False, max_cells=size - 1
                )


@pytest.mark.parametrize(
    "dimension", [b"", b'<dimension ref="A1"/>', b'<dimension ref="A1:XFD1048576"/>']
)
def test_max_cells_ignores_declared_dimension(dimension):
    reader = CalamineWorkbook.from_filelike(make_xlsx(GRID, dimension))
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=6)
    assert sheet.to_python() == [[1.0, "", 2.0], ["", 3.0, ""]]

    reader = CalamineWorkbook.from_filelike(make_xlsx(FAR_CELLS, dimension))
    with pytest.raises(CellLimitExceeded):
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=3_999_999)
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=4_000_000)
    assert (sheet.height, sheet.width) == (40_000, 100)


def test_max_cells_rows_out_of_order():
    data = (
        b'<row r="9"><c r="D9"><v>1</v></c><c r="C9"><v>2</v></c></row>'
        b'<row r="2"><c r="B2"><v>3</v></c></row>'
    )
    reader = CalamineWorkbook.from_filelike(make_xlsx(data))
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False)
    limited = reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=24)
    assert (limited.start, limited.end) == (sheet.start, sheet.end) == ((1, 1), (8, 3))
    assert limited.to_python() == sheet.to_python()
    with pytest.raises(CellLimitExceeded):
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=23)


@pytest.mark.parametrize("options", [{}, {"max_cells": None}])
def test_max_cells_default_has_no_limit(options):
    reader = CalamineWorkbook.from_filelike(make_xlsx(FAR_CELLS))
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False, **options)
    assert (sheet.height, sheet.width) == (40_000, 100)


def test_max_cells_repeated_address():
    data = b'<row r="1">' + b'<c r="A1"><v>1</v></c>' * 4 + b"</row>"
    reader = CalamineWorkbook.from_filelike(make_xlsx(data))
    with pytest.raises(CellLimitExceeded):
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=3)
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=4)
    assert sheet.to_python() == [[1.0]]


@pytest.mark.parametrize("data", [b"", b'<row r="9"><c r="Z9"></c></row>'])
def test_max_cells_empty_sheet(data):
    reader = CalamineWorkbook.from_filelike(make_xlsx(data))
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=0)
    assert sheet.start is None
    assert sheet.to_python() == []


@pytest.mark.parametrize("filename", ["base.xls", "base.xlsb", "base.ods"])
def test_max_cells_not_supported(filename):
    reader = CalamineWorkbook.from_path(PATH / filename)
    for max_cells in (0, 1_000_000):
        with pytest.raises(CellLimitNotSupported, match="XLSX"):
            reader.get_sheet_by_name(
                "Sheet1", load_merged_cells=False, max_cells=max_cells
            )
    sheet = reader.get_sheet_by_name("Sheet1", load_merged_cells=False, max_cells=None)
    assert sheet.height == 1


def test_max_cells_errors():
    assert issubclass(CellLimitExceeded, CalamineError)
    assert issubclass(CellLimitNotSupported, CalamineError)
    reader = CalamineWorkbook.from_path(PATH / "base.xlsx")
    with pytest.raises(WorksheetNotFound):
        reader.get_sheet_by_name("Sheet4", load_merged_cells=False, max_cells=1)
    reader.close()
    with pytest.raises(WorkbookClosed):
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=1)


CORNERS = (
    b'<row r="1"><c r="A1"><v>1</v></c></row>'
    b'<row r="1048576"><c r="XFD1048576"><v>2</v></c></row>'
)


def test_max_cells_largest_grid():
    reader = CalamineWorkbook.from_filelike(make_xlsx(CORNERS))
    with pytest.raises(CellLimitExceeded):
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=1_000_000)
    # Calamine's own limit of 100,000,000 cells still applies
    with pytest.raises(CellLimitExceeded, match="max_cells=100000000"):
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=2**64 - 1)


def test_max_cells_stops_at_first_cell_over_limit():
    # A0 is not a valid address, so reading that far raises another error
    data = GRID + b'<row r="4"><c r="A0"><v>4</v></c></row>'
    reader = CalamineWorkbook.from_filelike(make_xlsx(data))
    with pytest.raises(CellLimitExceeded):
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=5)
    with pytest.raises(CalamineError) as error:
        reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=6)
    assert error.type is CalamineError


def test_max_cells_repeated_address_keeps_last_value():
    data = b'<row r="1"><c r="A1"><v>1</v></c><c r="A1"><v>2</v></c></row>'
    reader = CalamineWorkbook.from_filelike(make_xlsx(data))
    for options in ({}, {"max_cells": 2}):
        sheet = reader.get_sheet_by_index(0, load_merged_cells=False, **options)
        assert sheet.to_python() == [[2.0]]


@pytest.mark.skipif(sys.platform != "linux", reason="needs RLIMIT_AS")
@pytest.mark.parametrize(
    "last_row, expected",
    [
        (b"", "(1, 1)"),
        (
            b'<row r="1048576"><c r="XFD1048576"><v>1</v></c></row>',
            "CellLimitExceeded",
        ),
    ],
)
def test_max_cells_copies_only_text_that_is_kept(last_row, expected, tmp_path):
    # 999 cells share a 1 MB string, so copying it for each cell needs about 1 GB
    data = b'<row r="1">' + b'<c r="A1" t="s"><v>0</v></c>' * 999 + b"</row>"
    path = tmp_path / "text.xlsx"
    with ZipFile(make_xlsx(data + last_row)) as src, ZipFile(path, "w") as dst:
        for name in src.namelist():
            content = src.read(name)
            if name == "xl/sharedStrings.xml":
                content = b"<sst><si><t>" + b"x" * 1_000_000 + b"</t></si></sst>"
            dst.writestr(name, content)
    code = """
import resource, sys
from python_calamine import CalamineWorkbook, CellLimitExceeded
resource.setrlimit(resource.RLIMIT_CORE, (0, 0))
# Some Python builds reserve a lot of address space at startup, so add to that
with open("/proc/self/statm") as statm:
    used = int(statm.read().split()[0]) * resource.getpagesize()
resource.setrlimit(resource.RLIMIT_AS, (used + 512 * 1024 * 1024,) * 2)
reader = CalamineWorkbook.from_path(sys.argv[1])
try:
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False, max_cells=1000)
    print((sheet.height, sheet.width))
except CellLimitExceeded:
    print("CellLimitExceeded")
"""
    result = subprocess.run(
        [sys.executable, "-c", code, str(path)], capture_output=True, text=True
    )
    assert (result.returncode, result.stdout.strip()) == (0, expected), result.stderr
