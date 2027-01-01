use std::fs::File;
use std::io::{BufReader, Cursor, Read, Seek};
use std::path::{Path, PathBuf};

use calamine::{
    open_workbook_auto, open_workbook_auto_from_rs, Cell, Data, DataRef, Dimensions,
    Error as CalamineCrateError, Range, Reader, Sheets, Xlsx, XlsxError, MAX_CELLS,
};
use pyo3::exceptions::{PyDeprecationWarning, PyTypeError};
use pyo3::prelude::*;
use pyo3::types::PyType;
use pyo3_file::PyFileLikeObject;

use super::sheet::LoadState;
use crate::{
    CalamineSheet, CalamineTable, Error, SheetMetadata, WorkbookProperties, WorksheetNotFound,
};

enum SheetsEnum {
    File(Sheets<BufReader<File>>),
    FileLike(Sheets<Cursor<Vec<u8>>>),
    None,
}

enum WorkbookType {
    Xls,
    Xlsx,
    Xlsb,
    Ods,
}

impl From<&SheetsEnum> for WorkbookType {
    fn from(sheets: &SheetsEnum) -> Self {
        match sheets {
            SheetsEnum::File(f) => match f {
                Sheets::Xls(_) => WorkbookType::Xls,
                Sheets::Xlsx(_) => WorkbookType::Xlsx,
                Sheets::Xlsb(_) => WorkbookType::Xlsb,
                Sheets::Ods(_) => WorkbookType::Ods,
            },
            SheetsEnum::FileLike(f) => match f {
                Sheets::Xls(_) => WorkbookType::Xls,
                Sheets::Xlsx(_) => WorkbookType::Xlsx,
                Sheets::Xlsb(_) => WorkbookType::Xlsb,
                Sheets::Ods(_) => WorkbookType::Ods,
            },
            SheetsEnum::None => unreachable!(),
        }
    }
}

impl SheetsEnum {
    fn sheets_metadata(&self) -> Vec<SheetMetadata> {
        match self {
            SheetsEnum::File(f) => f.sheets_metadata(),
            SheetsEnum::FileLike(f) => f.sheets_metadata(),
            SheetsEnum::None => unreachable!(),
        }
        .iter()
        .map(|s| SheetMetadata::new(s.name.clone(), s.typ, s.visible))
        .collect()
    }

    fn sheet_names(&self) -> Vec<String> {
        match self {
            SheetsEnum::File(f) => f.sheet_names(),
            SheetsEnum::FileLike(f) => f.sheet_names(),
            SheetsEnum::None => unreachable!(),
        }
    }

    fn workbook_properties(&mut self) -> Result<WorkbookProperties, Error> {
        match self {
            SheetsEnum::File(f) => f.workbook_properties().map_err(Error::Calamine),
            SheetsEnum::FileLike(f) => f.workbook_properties().map_err(Error::Calamine),
            SheetsEnum::None => Err(Error::WorkbookClosed),
        }
        .map(WorkbookProperties::from)
    }

    fn worksheet_range(
        &mut self,
        name: &str,
        max_cells: Option<u64>,
    ) -> Result<Range<Data>, Error> {
        fn read_range<RS: Read + Seek>(
            sheets: &mut Sheets<RS>,
            name: &str,
            max_cells: Option<u64>,
        ) -> Result<Range<Data>, Error> {
            match (sheets, max_cells) {
                (sheets, None) => sheets.worksheet_range(name).map_err(Error::Calamine),
                (Sheets::Xlsx(xlsx), Some(max_cells)) => {
                    xlsx_range_with_limit(xlsx, name, max_cells)
                }
                _ => Err(Error::CellLimitNotSupported),
            }
        }

        match self {
            SheetsEnum::File(f) => read_range(f, name, max_cells),
            SheetsEnum::FileLike(f) => read_range(f, name, max_cells),
            SheetsEnum::None => Err(Error::WorkbookClosed),
        }
    }

    fn worksheet_merge_cells(
        &mut self,
        name: &str,
        load: Option<bool>,
    ) -> Result<LoadState<Vec<Dimensions>>, Error> {
        fn read_merged_cells<RS: Read + Seek>(
            sheets: &mut Sheets<RS>,
            name: &str,
            load: Option<bool>,
        ) -> Result<LoadState<Vec<Dimensions>>, Error> {
            match sheets {
                Sheets::Ods(_) if load == Some(true) => return Err(Error::MergedCellsNotSupported),
                Sheets::Ods(_) => return Ok(LoadState::NotSupported),
                _ if load == Some(false) => return Ok(LoadState::NotLoaded),
                Sheets::Xls(xls) => xls
                    .merge_cells_by_sheet_name(name)
                    .map_err(CalamineCrateError::Xls),
                Sheets::Xlsx(xlsx) => xlsx
                    .merge_cells_by_sheet_name(name)
                    .map_err(CalamineCrateError::Xlsx),
                Sheets::Xlsb(xlsb) => xlsb
                    .merge_cells_by_sheet_name(name)
                    .map_err(CalamineCrateError::Xlsb),
            }
            .map(LoadState::Loaded)
            .map_err(Error::Calamine)
        }

        match self {
            SheetsEnum::File(f) => read_merged_cells(f, name, load),
            SheetsEnum::FileLike(f) => read_merged_cells(f, name, load),
            SheetsEnum::None => Err(Error::WorkbookClosed),
        }
    }

    fn worksheet_hyperlinks(
        &mut self,
        name: &str,
        load: bool,
    ) -> Result<LoadState<Vec<calamine::Hyperlink>>, Error> {
        match self {
            SheetsEnum::None => return Err(Error::WorkbookClosed),
            SheetsEnum::File(Sheets::Xlsx(xlsx)) if load => xlsx.hyperlinks_by_sheet_name(name),
            SheetsEnum::FileLike(Sheets::Xlsx(xlsx)) if load => xlsx.hyperlinks_by_sheet_name(name),
            SheetsEnum::File(Sheets::Xlsx(_)) | SheetsEnum::FileLike(Sheets::Xlsx(_)) => {
                return Ok(LoadState::NotLoaded)
            }
            _ if load => return Err(Error::HyperlinksNotSupported),
            _ => return Ok(LoadState::NotSupported),
        }
        .map(LoadState::Loaded)
        .map_err(CalamineCrateError::Xlsx)
        .map_err(Error::Calamine)
    }

    fn load_tables(&mut self) -> Result<(), Error> {
        match self {
            SheetsEnum::File(f) => match f {
                Sheets::Xlsx(xlsx_f) => xlsx_f
                    .load_tables()
                    .map_err(CalamineCrateError::Xlsx)
                    .map_err(Error::Calamine),
                _ => Err(Error::TablesNotSupported),
            },
            SheetsEnum::FileLike(f) => match f {
                Sheets::Xlsx(xlsx_f) => xlsx_f
                    .load_tables()
                    .map_err(CalamineCrateError::Xlsx)
                    .map_err(Error::Calamine),
                _ => Err(Error::TablesNotSupported),
            },
            SheetsEnum::None => Err(Error::WorkbookClosed),
        }
    }

    fn table_names(&self) -> Result<Vec<String>, Error> {
        match self {
            SheetsEnum::File(f) => match f {
                Sheets::Xlsx(xlsx_f) => Ok(xlsx_f.table_names()),
                _ => Err(Error::TablesNotSupported),
            },
            SheetsEnum::FileLike(f) => match f {
                Sheets::Xlsx(xlsx_f) => Ok(xlsx_f.table_names()),
                _ => Err(Error::TablesNotSupported),
            },
            SheetsEnum::None => Err(Error::WorkbookClosed),
        }
        .map(|v| {
            v.iter()
                .map(|s| s.to_owned().to_owned())
                .collect::<Vec<String>>()
        })
    }

    fn get_table_by_name(&mut self, name: &str) -> Result<CalamineTable, Error> {
        match self {
            SheetsEnum::File(f) => match f {
                Sheets::Xlsx(xlsx_f) => xlsx_f
                    .table_by_name(name)
                    .map_err(CalamineCrateError::Xlsx)
                    .map_err(Error::Calamine)
                    .map(|t| {
                        CalamineTable::new(
                            t.name().to_owned(),
                            t.sheet_name().to_owned(),
                            t.columns().iter().map(|s| s.to_owned()).collect(),
                            t.data().to_owned(),
                        )
                    }),
                _ => Err(Error::TablesNotSupported),
            },
            SheetsEnum::FileLike(f) => match f {
                Sheets::Xlsx(xlsx_f) => xlsx_f
                    .table_by_name(name)
                    .map_err(CalamineCrateError::Xlsx)
                    .map_err(Error::Calamine)
                    .map(|t| {
                        CalamineTable::new(
                            t.name().to_owned(),
                            t.sheet_name().to_owned(),
                            t.columns().iter().map(|s| s.to_owned()).collect(),
                            t.data().to_owned(),
                        )
                    }),
                _ => Err(Error::TablesNotSupported),
            },
            SheetsEnum::None => Err(Error::WorkbookClosed),
        }
    }
}

// Build the same range as Xlsx::worksheet_range, but check the limit while reading cells.
// The dimensions declared in the file can be wrong, so only real cell positions count.
fn xlsx_range_with_limit<RS: Read + Seek>(
    xlsx: &mut Xlsx<RS>,
    name: &str,
    max_cells: u64,
) -> Result<Range<Data>, Error> {
    let xlsx_error = |err| Error::Calamine(CalamineCrateError::Xlsx(err));
    let mut reader = match xlsx.worksheet_cells_reader(name) {
        Ok(reader) => reader,
        Err(XlsxError::NotAWorksheet(_)) => return Ok(Range::default()),
        Err(err) => return Err(xlsx_error(err)),
    };

    // Calamine's own limit still applies.
    let max_cells = max_cells.min(MAX_CELLS as u64);
    let mut cells = Vec::new();
    let mut start = (u32::MAX, u32::MAX);
    let mut end = (0, 0);
    while let Some(cell) = reader.next_cell().map_err(xlsx_error)? {
        if matches!(cell.get_value(), DataRef::Empty) {
            continue;
        }
        let (row, col) = cell.get_position();
        start = (start.0.min(row), start.1.min(col));
        end = (end.0.max(row), end.1.max(col));
        let grid = (u64::from(end.0 - start.0) + 1) * (u64::from(end.1 - start.1) + 1);
        // Repeated addresses grow the list of cells without growing the grid.
        if grid > max_cells || cells.len() as u64 >= max_cells {
            return Err(Error::CellLimitExceeded(max_cells));
        }
        cells.push(cell);
    }
    if cells.is_empty() {
        return Ok(Range::default());
    }

    // Keep the last value of a repeated address, and copy text only for that one.
    cells.sort_by_key(Cell::get_position);
    let mut range = Range::new(start, end);
    for (i, cell) in cells.iter().enumerate() {
        let position = cell.get_position();
        if cells.get(i + 1).map(Cell::get_position) != Some(position) {
            range.set_value(position, Data::from(cell.get_value().clone()));
        }
    }
    Ok(range)
}

// Reserve None for an omitted argument. An explicit Python None is not a bool.
fn explicit_bool(value: &Bound<'_, PyAny>) -> PyResult<Option<bool>> {
    value.extract().map(Some)
}

fn warn_implicit_load_merged_cells(py: Python<'_>, value: Option<bool>) -> PyResult<()> {
    if value.is_some() {
        return Ok(());
    }
    PyErr::warn(
        py,
        &py.get_type::<PyDeprecationWarning>(),
        c"The default load_merged_cells=True is deprecated and will change to False in a future release. \
          Pass load_merged_cells=True for XLSX, XLS or XLSB to load merged cell ranges or load_merged_cells=False to skip them.",
        1,
    )
}

#[pyclass]
pub struct CalamineWorkbook {
    #[pyo3(get)]
    path: Option<String>,
    workbook_type: WorkbookType,
    sheets: SheetsEnum,
    #[pyo3(get)]
    sheets_metadata: Vec<SheetMetadata>,
    #[pyo3(get)]
    sheet_names: Vec<String>,
    table_names: Option<Vec<String>>,
}

#[pymethods]
impl CalamineWorkbook {
    fn __repr__(&self) -> PyResult<String> {
        match &self.path {
            Some(path) => Ok(format!("CalamineWorkbook(path='{path}')")),
            None => Ok("CalamineWorkbook(path='bytes')".to_string()),
        }
    }

    #[classmethod]
    #[pyo3(name = "from_object", signature = (path_or_filelike, load_tables=false))]
    fn py_from_object(
        _cls: &Bound<'_, PyType>,
        py: Python<'_>,
        path_or_filelike: Py<PyAny>,
        load_tables: bool,
    ) -> PyResult<Self> {
        Self::from_object(py, path_or_filelike, load_tables)
    }

    #[classmethod]
    #[pyo3(name = "from_filelike", signature = (filelike, load_tables=false))]
    fn py_from_filelike(
        _cls: &Bound<'_, PyType>,
        py: Python<'_>,
        filelike: Py<PyAny>,
        load_tables: bool,
    ) -> PyResult<Self> {
        py.detach(|| Self::from_filelike(filelike, load_tables))
    }

    #[classmethod]
    #[pyo3(name = "from_path", signature = (path, load_tables=false))]
    fn py_from_path(
        _cls: &Bound<'_, PyType>,
        py: Python<'_>,
        path: Py<PyAny>,
        load_tables: bool,
    ) -> PyResult<Self> {
        if let Ok(path) = path.extract::<PathBuf>(py) {
            return py.detach(|| Self::from_path(&path, load_tables));
        }

        Err(PyTypeError::new_err(""))
    }

    #[pyo3(
        name = "get_sheet_by_name",
        signature = (name, *, load_merged_cells=None, load_hyperlinks=false, max_cells=None),
        text_signature = "($self, name, *, load_merged_cells=True, load_hyperlinks=False, max_cells=None)"
    )]
    fn py_get_sheet_by_name(
        &mut self,
        py: Python<'_>,
        name: &str,
        #[pyo3(from_py_with = explicit_bool)] load_merged_cells: Option<bool>,
        load_hyperlinks: bool,
        max_cells: Option<u64>,
    ) -> PyResult<CalamineSheet> {
        warn_implicit_load_merged_cells(py, load_merged_cells)?;
        py.detach(|| self.get_sheet_by_name(name, load_merged_cells, load_hyperlinks, max_cells))
    }

    #[pyo3(
        name = "get_sheet_by_index",
        signature = (index, *, load_merged_cells=None, load_hyperlinks=false, max_cells=None),
        text_signature = "($self, index, *, load_merged_cells=True, load_hyperlinks=False, max_cells=None)"
    )]
    fn py_get_sheet_by_index(
        &mut self,
        py: Python<'_>,
        index: usize,
        #[pyo3(from_py_with = explicit_bool)] load_merged_cells: Option<bool>,
        load_hyperlinks: bool,
        max_cells: Option<u64>,
    ) -> PyResult<CalamineSheet> {
        warn_implicit_load_merged_cells(py, load_merged_cells)?;
        py.detach(|| self.get_sheet_by_index(index, load_merged_cells, load_hyperlinks, max_cells))
    }

    #[getter]
    fn table_names(&self) -> PyResult<Vec<String>> {
        match &self.workbook_type {
            WorkbookType::Xlsx => match &self.table_names {
                Some(v) => Ok(v.clone()),
                None => Err(Error::TablesNotLoaded.into()),
            },
            _ => Err(Error::TablesNotSupported.into()),
        }
    }

    #[getter]
    fn workbook_properties(&mut self, py: Python<'_>) -> PyResult<WorkbookProperties> {
        py.detach(|| Ok(self.sheets.workbook_properties()?))
    }

    #[pyo3(name = "get_table_by_name")]
    fn py_get_table_by_name(&mut self, py: Python<'_>, name: &str) -> PyResult<CalamineTable> {
        py.detach(|| self.get_table_by_name(name))
    }

    fn close(&mut self) -> PyResult<()> {
        match self.sheets {
            SheetsEnum::None => Err(Error::WorkbookClosed.into()),
            _ => {
                self.sheets = SheetsEnum::None;
                Ok(())
            }
        }
    }

    fn __enter__(slf: Py<Self>) -> Py<Self> {
        slf
    }

    fn __exit__(&mut self, _exc_type: Py<PyAny>, _exc_value: Py<PyAny>, _traceback: Py<PyAny>) {
        self.sheets = SheetsEnum::None;
    }
}

impl CalamineWorkbook {
    pub fn from_object(
        py: Python<'_>,
        path_or_filelike: Py<PyAny>,
        load_tables: bool,
    ) -> PyResult<Self> {
        if let Ok(path) = path_or_filelike.extract::<PathBuf>(py) {
            return py.detach(|| Self::from_path(&path, load_tables));
        }

        py.detach(|| Self::from_filelike(path_or_filelike, load_tables))
    }

    pub fn from_filelike(filelike: Py<PyAny>, load_tables: bool) -> PyResult<Self> {
        let mut buf = vec![];
        PyFileLikeObject::with_requirements(filelike, true, false, true, false)?
            .read_to_end(&mut buf)?;
        let reader = Cursor::new(buf);
        let mut sheets =
            SheetsEnum::FileLike(open_workbook_auto_from_rs(reader).map_err(Error::Calamine)?);
        let sheet_names = sheets.sheet_names().to_owned();
        let sheets_metadata = sheets.sheets_metadata().to_owned();

        let mut table_names: Option<Vec<String>> = None;
        if load_tables {
            sheets.load_tables()?;
            table_names = Some(sheets.table_names()?);
        }

        Ok(Self {
            path: None,
            workbook_type: WorkbookType::from(&sheets),
            sheets,
            sheets_metadata,
            sheet_names,
            table_names,
        })
    }

    pub fn from_path(path: &Path, load_tables: bool) -> PyResult<Self> {
        let mut sheets = SheetsEnum::File(open_workbook_auto(path).map_err(Error::Calamine)?);
        let sheet_names = sheets.sheet_names().to_owned();
        let sheets_metadata = sheets.sheets_metadata().to_owned();

        let mut table_names: Option<Vec<String>> = None;
        if load_tables {
            sheets.load_tables()?;
            table_names = Some(sheets.table_names()?);
        }
        Ok(Self {
            path: Some(path.to_string_lossy().into_owned()),
            workbook_type: WorkbookType::from(&sheets),
            sheets,
            sheets_metadata,
            sheet_names,
            table_names,
        })
    }

    fn get_sheet_by_name(
        &mut self,
        name: &str,
        load_merged_cells: Option<bool>,
        load_hyperlinks: bool,
        max_cells: Option<u64>,
    ) -> PyResult<CalamineSheet> {
        let range = self.sheets.worksheet_range(name, max_cells)?;
        let merged_cells = self.sheets.worksheet_merge_cells(name, load_merged_cells)?;
        let hyperlinks = self.sheets.worksheet_hyperlinks(name, load_hyperlinks)?;
        Ok(CalamineSheet::new(
            name.to_owned(),
            range,
            merged_cells,
            hyperlinks,
        ))
    }

    fn get_sheet_by_index(
        &mut self,
        index: usize,
        load_merged_cells: Option<bool>,
        load_hyperlinks: bool,
        max_cells: Option<u64>,
    ) -> PyResult<CalamineSheet> {
        let name = self
            .sheet_names
            .get(index)
            .ok_or_else(|| WorksheetNotFound::new_err(format!("Worksheet '{index}' not found")))?
            .to_string();
        self.get_sheet_by_name(&name, load_merged_cells, load_hyperlinks, max_cells)
    }

    fn get_table_by_name(&mut self, name: &str) -> PyResult<CalamineTable> {
        match &self.workbook_type {
            WorkbookType::Xlsx => match &self.table_names {
                Some(_) => Ok(self.sheets.get_table_by_name(name)?),
                None => Err(Error::TablesNotLoaded.into()),
            },
            _ => Err(Error::TablesNotSupported.into()),
        }
    }
}
