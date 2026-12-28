from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from python_calamine import (
    CalamineError,
    CalamineWorkbook,
    Hyperlink,
    HyperlinksNotLoaded,
    HyperlinksNotSupported,
    MergedCellsNotLoaded,
)

PATH = Path(__file__).parent / "data"
LINKS = PATH / "hyperlinks_escaped.xlsx"  # From tafia/calamine


def test_hyperlinks_xlsx():
    with CalamineWorkbook.from_path(LINKS) as reader:
        sheet = reader.get_sheet_by_name(
            "Links", load_merged_cells=False, load_hyperlinks=True
        )

    hyperlinks = sheet.hyperlinks
    assert isinstance(hyperlinks[0], Hyperlink)
    assert sheet.to_python()[0][0] == "calamine repo"
    with pytest.raises(MergedCellsNotLoaded):
        sheet.merged_cell_ranges
    assert [
        (h.range, h.target, h.location, h.displayed_text, h.tooltip) for h in hyperlinks
    ] == [
        (
            ((0, 0), (0, 0)),
            "https://example.com/search?q=a&page=2",
            None,
            None,
            None,
        ),
        (((0, 1), (1, 2)), "mailto:foo@example.com", None, None, "Email Foo"),
        (
            ((1, 0), (1, 0)),
            "https://www.rust-lang.org/",
            None,
            '"Rust" <home> &amp;',
            "Rust & Cargo",
        ),
        (((2, 0), (2, 0)), None, "'R&D'!B5", "Sheet2 B5", None),
        (((3, 0), (3, 0)), "file:///Book2.xlsx", None, None, None),
        (((4, 0), (4, 0)), "file:///..\\Sales\\Book2.xlsx", None, None, None),
        (((5, 0), (5, 0)), "file:///C:\\Temp\\Book1.xlsx", None, None, None),
        (((6, 0), (6, 0)), "file:///Book2.xlsx", "Sheet1!A1", None, None),
        (((7, 0), (7, 0)), "file:///Book2.xlsx", "'Sales Data'!A1:G5", None, None),
    ]


def test_hyperlinks_filelike():
    reader = CalamineWorkbook.from_filelike(BytesIO(LINKS.read_bytes()))
    sheet = reader.get_sheet_by_index(0, load_merged_cells=True, load_hyperlinks=True)
    links = sheet.hyperlinks
    assert links[1].range == sheet.merged_cell_ranges[0]
    with pytest.raises(AttributeError):
        links[0].target = None
    links.clear()
    assert len(sheet.hyperlinks) == 9

    empty = reader.get_sheet_by_index(1, load_merged_cells=False, load_hyperlinks=True)
    assert empty.hyperlinks == []


def test_hyperlinks_opt_in():
    reader = CalamineWorkbook.from_path(LINKS)
    sheet = reader.get_sheet_by_name("Links", load_merged_cells=True)
    assert sheet.merged_cell_ranges == [((0, 1), (1, 2))]
    with pytest.raises(HyperlinksNotLoaded, match="load_hyperlinks=True"):
        sheet.hyperlinks


def test_skip_invalid_hyperlink():
    buffer = BytesIO()
    with ZipFile(LINKS) as src, ZipFile(buffer, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b'ref="A1" r:id=', b'ref="A1:A2:A3" r:id=')
            dst.writestr(name, data)
    buffer.seek(0)
    reader = CalamineWorkbook.from_filelike(buffer)
    sheet = reader.get_sheet_by_index(0, load_merged_cells=False)
    assert sheet.to_python()[0][0] == "calamine repo"
    with pytest.raises(CalamineError):
        reader.get_sheet_by_index(0, load_merged_cells=False, load_hyperlinks=True)


@pytest.mark.parametrize("file", ["base.ods", "base.xls", "base.xlsb"])
def test_hyperlinks_not_supported(file):
    reader = CalamineWorkbook.from_object(PATH / file)

    sheet = reader.get_sheet_by_index(0, load_merged_cells=False)
    with pytest.raises(HyperlinksNotSupported, match="XLSX"):
        sheet.hyperlinks
    with pytest.raises(HyperlinksNotSupported, match="XLSX"):
        reader.get_sheet_by_index(0, load_merged_cells=False, load_hyperlinks=True)
