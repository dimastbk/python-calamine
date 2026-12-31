import os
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


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (b"999999999", timedelta(days=999999999)),
        (b"-999999999", timedelta(days=-999999999)),
        (b"1000000000", 1000000000.0),
        (b"-1000000000", -1000000000.0),
        (b"1e+21", 1e21),
    ],
)
def test_xlsx_duration_out_of_range(value, expected):
    buffer = BytesIO()
    with ZipFile(PATH / "base.xlsx") as src, ZipFile(buffer, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                # 255:10:10
                assert data.count(b"<v>10.6320601851852</v>") == 1
                data = data.replace(
                    b"<v>10.6320601851852</v>", b"<v>" + value + b"</v>"
                )
            dst.writestr(name, data)
    buffer.seek(0)

    rows = CalamineWorkbook.from_filelike(buffer).get_sheet_by_index(0).to_python()
    assert rows[0][-1] == expected
    assert type(rows[0][-1]) is type(expected)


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
