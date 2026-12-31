# python-calamine
[![PyPI - Version](https://img.shields.io/pypi/v/python-calamine)](https://pypi.org/project/python-calamine/)
[![Conda Version](https://img.shields.io/conda/vn/conda-forge/python-calamine.svg)](https://anaconda.org/conda-forge/python-calamine)
![Python Version from PEP 621 TOML](https://img.shields.io/python/required-version-toml?tomlFilePath=https%3A%2F%2Fraw.githubusercontent.com%2Fdimastbk%2Fpython-calamine%2Fmaster%2Fpyproject.toml)


Python binding for beautiful Rust's library for reading excel and odf file - [calamine](https://github.com/tafia/calamine).

### Is used
* [calamine](https://github.com/tafia/calamine)
* [pyo3](https://github.com/PyO3/pyo3)
* [maturin](https://github.com/PyO3/maturin)

### Installation
Pypi:
```
pip install python-calamine
```
Conda:
```
conda install -c conda-forge python-calamine
```

### Example
```python
from python_calamine import CalamineWorkbook

workbook = CalamineWorkbook.from_path("file.xlsx")
workbook.sheet_names
# ["Sheet1", "Sheet2"]

workbook.get_sheet_by_name("Sheet1", load_merged_cells=False).to_python()
# [
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ]
```

**Deprecation notice**

The default for `load_merged_cells` will change from `True` to `False` in a
future release. Omitting it from `get_sheet_by_name()` or `get_sheet_by_index()`
now emits a `DeprecationWarning`.

Pass `load_merged_cells=True` to load merged cell ranges for XLSX, XLS and
XLSB sheets. The property returns a list of ranges, or an empty list if the
sheet has no merged cells.

```python
sheet = workbook.get_sheet_by_name("Sheet1", load_merged_cells=True)
ranges = sheet.merged_cell_ranges
```

If you only need cell values, pass `load_merged_cells=False` to skip the
extra worksheet scan for XLSX and XLSB files. Accessing
`sheet.merged_cell_ranges` after skipping the lookup on an Excel sheet
raises `MergedCellsNotLoaded`.

For ODS files, explicitly passing `load_merged_cells=True` raises
`MergedCellsNotSupported`. You can still read rows with
`load_merged_cells=False` or by omitting the flag. Accessing
`sheet.merged_cell_ranges` on an ODS sheet raises `MergedCellsNotSupported`
in either case. Both exceptions inherit from `CalamineError`.

**Worksheet hyperlinks**

Pass `load_hyperlinks=True` to `get_sheet_by_name()` or `get_sheet_by_index()`
to read XLSX hyperlinks. This option defaults to `False` because reading
hyperlinks requires an extra scan of the worksheet.

```python
with CalamineWorkbook.from_path("links.xlsx") as workbook:
    sheet = workbook.get_sheet_by_name(
        "Links", load_merged_cells=False, load_hyperlinks=True
    )

for link in sheet.hyperlinks:
    print(link.range, link.target, link.location)
```

Each `Hyperlink` has a zero-based, inclusive `range` of worksheet coordinates.
For example, B1:C2 is `((0, 1), (1, 2))`. External links have a `target`.
Internal links use `location`, which can also point inside an external file.
The optional `displayed_text` and `tooltip` come from the link metadata.
Cell values stay unchanged. Excel `HYPERLINK()` formulas are not evaluated.

`sheet.hyperlinks` returns an empty list if the sheet has no links and raises
`HyperlinksNotLoaded` if loading was skipped on an XLSX sheet. For XLS, XLSB
and ODS, requesting links or accessing the property raises
`HyperlinksNotSupported`. Both exceptions inherit from `CalamineError`.

**Limiting worksheet size**

A small file can hold two cells that are far apart, and the grid between them can
take a lot of memory. Pass `max_cells` to `get_sheet_by_name()` or
`get_sheet_by_index()` to stop reading an XLSX sheet before that grid is built.
This option defaults to `None`, which sets no limit of its own.

```python
from python_calamine import CalamineWorkbook, CellLimitExceeded

workbook = CalamineWorkbook.from_path("file.xlsx")
try:
    sheet = workbook.get_sheet_by_name(
        "Sheet1", load_merged_cells=False, max_cells=1_000_000
    )
except CellLimitExceeded:
    print("Sheet1 is too large")
```

The limit is the number of rows times the number of columns, from the first used
cell to the last one, including the blank cells between them. Reading also stops if
the file stores more than `max_cells` non-empty cells, for example by repeating an
address.

The limit applies to each sheet separately, not to the whole workbook. It does not
cover:

- Text. It is copied for each cell that uses it, so a long text used by many cells
  can take a lot of memory.
- Merged cell ranges and hyperlinks, if they are loaded.
- `get_table_by_name()`, which reads the whole sheet without a limit.
- The padding that `to_python(skip_empty_area=False)` and `iter_rows()` add before the
  first used cell. If the data starts far from A1, `to_python(skip_empty_area=False)`
  can run out of memory and abort the process.

Calamine has its own limit of 100,000,000 cells, so a higher `max_cells` has the same
effect as 100,000,000.

For XLS, XLSB and ODS, passing `max_cells` raises `CellLimitNotSupported`. Both
exceptions inherit from `CalamineError`.

**Reading rows**

By default, Calamine skips empty rows and columns before the data. Set `skip_empty_area` to `False` to keep them. In this example, the data starts in A2, so the result includes an empty first row.
```python
from python_calamine import CalamineWorkbook

workbook = CalamineWorkbook.from_path("file.xlsx")
sheet = workbook.get_sheet_by_name("Sheet1", load_merged_cells=False)
sheet.to_python(skip_empty_area=False)
# [
# ["",  "",  "",  "",  "",  "",  ""],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ]
```

By default, blank cells, empty strings, and spreadsheet errors all become
`""`. The methods `sheet.to_python()`, `sheet.iter_rows()`, and
`table.to_python()` accept two independent keyword arguments.

- `empty_as_none=True` returns `None` for blank cells and any padding included
  in the result. Empty strings stay `""` when the workbook stores them as text,
  including cached formula results.
- `preserve_errors=True` returns a `CellError` for each spreadsheet error.
  With this option off, errors remain `""` even when `empty_as_none=True`.

For example, if A1 contains a formula with a cached empty string and A2 is blank,
you can distinguish them in one read.

```python
sheet = workbook.get_sheet_by_index(0, load_merged_cells=False)
sheet.to_python(empty_as_none=True)
# [["", "x"], [None, "x"]]
```

You can combine both options when iterating over rows.

```python
from python_calamine import CellError

for row in sheet.iter_rows(preserve_errors=True, empty_as_none=True):
    for cell in row:
        if isinstance(cell, CellError):
            print(cell.type, cell.value)
            # CellErrorType.Ref #REF!
            # CellErrorType.Other #ССЫЛКА!
```

Unrecognized errors, including localized ODS errors, keep their text in
`value` and have type `CellErrorType.Other`. The specific error `#UNKNOWN!`
has type `CellErrorType.Unknown`. Literal text stays a string.

Workbook document properties, such as the author, are available for xlsx, xlsb, xls and ods files.
```python
from python_calamine import CalamineWorkbook

properties = CalamineWorkbook.from_path("file.xlsx").workbook_properties
properties.creator
# "John"
properties.last_modified_by
# "Jane"
properties.modified
# datetime.datetime(2024, 6, 20, 14, 22, tzinfo=datetime.timezone.utc)
properties.custom_properties
# {"Department": "Finance"}
```

Pandas 2.2 and above have built-in support of python-calamine.

Also, you can find additional examples in [tests](https://github.com/dimastbk/python-calamine/blob/master/tests/test_base.py).

### Development

You'll need rust [installed](https://rustup.rs/).

```shell
# clone this repo or your fork
git clone git@github.com:dimastbk/python-calamine.git
cd python-calamine
# create a new virtual env
python3 -m venv env
source env/bin/activate
# install dev dependencies and install python-calamine
pip install --group dev -e .  # required pip 25.1 and above
# lint code
pre-commit run --all-files
# test code
pytest
```
