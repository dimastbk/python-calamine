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

workbook.get_sheet_by_name("Sheet1").to_python()
# [
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ]
```

By default, Calamine skips empty rows and columns before the data. Set `skip_empty_area` to `False` to keep them. In this example, the data starts in A2, so the result includes an empty first row.
```python
from python_calamine import CalamineWorkbook

workbook = CalamineWorkbook.from_path("file.xlsx")
workbook.get_sheet_by_name("Sheet1").to_python(skip_empty_area=False)
# [
# ["",  "",  "",  "",  "",  "",  ""],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ["1",  "2",  "3",  "4",  "5",  "6",  "7"],
# ]
```

By default, empty cells are returned as `""`. Set `empty_as_none=True` on
`to_python()` or `iter_rows()` to return `None` for empty cells instead; actual
empty strings remain `""` when the underlying format preserves them. This also
applies to leading empty rows or columns included in the result. Error values
retain their existing conversion.

```python
sheet = CalamineWorkbook.from_path("file.xlsx").get_sheet_by_name("Sheet1")
rows = sheet.to_python(empty_as_none=True)
for row in sheet.iter_rows(empty_as_none=True):
    print(row)
```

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
