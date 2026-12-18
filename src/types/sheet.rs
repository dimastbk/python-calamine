use std::fmt::Display;
use std::sync::Arc;

use calamine::{Data, Dimensions, Range, Rows, SheetType, SheetVisible};
use pyo3::class::basic::CompareOp;
use pyo3::prelude::*;
use pyo3::types::PyList;

use crate::{CalamineWorkbook, CellValue};

#[pyclass(eq, eq_int, from_py_object)]
#[derive(Clone, Debug, PartialEq)]
pub enum SheetTypeEnum {
    /// WorkSheet
    WorkSheet,
    /// DialogSheet
    DialogSheet,
    /// MacroSheet
    MacroSheet,
    /// ChartSheet
    ChartSheet,
    /// VBA module
    Vba,
}

impl Display for SheetTypeEnum {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "SheetTypeEnum.{self:?}")
    }
}

impl From<SheetType> for SheetTypeEnum {
    fn from(value: SheetType) -> Self {
        match value {
            SheetType::WorkSheet => Self::WorkSheet,
            SheetType::DialogSheet => Self::DialogSheet,
            SheetType::MacroSheet => Self::MacroSheet,
            SheetType::ChartSheet => Self::ChartSheet,
            SheetType::Vba => Self::Vba,
        }
    }
}

#[pyclass(eq, eq_int, from_py_object)]
#[derive(Clone, Debug, PartialEq)]
pub enum SheetVisibleEnum {
    /// Visible
    Visible,
    /// Hidden
    Hidden,
    /// The sheet is hidden and cannot be displayed using the user interface. It is supported only by Excel formats.
    VeryHidden,
}

impl Display for SheetVisibleEnum {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "SheetVisibleEnum.{self:?}")
    }
}

impl From<SheetVisible> for SheetVisibleEnum {
    fn from(value: SheetVisible) -> Self {
        match value {
            SheetVisible::Visible => Self::Visible,
            SheetVisible::Hidden => Self::Hidden,
            SheetVisible::VeryHidden => Self::VeryHidden,
        }
    }
}

type MergedCellRange = ((u32, u32), (u32, u32));

#[pyclass(from_py_object)]
#[derive(Clone, PartialEq)]
pub struct SheetMetadata {
    #[pyo3(get)]
    name: String,
    #[pyo3(get)]
    typ: SheetTypeEnum,
    #[pyo3(get)]
    visible: SheetVisibleEnum,
}

#[pymethods]
impl SheetMetadata {
    // implementation of some methods for testing
    #[new]
    fn py_new(name: &str, typ: SheetTypeEnum, visible: SheetVisibleEnum) -> Self {
        SheetMetadata {
            name: name.to_string(),
            typ,
            visible,
        }
    }

    fn __repr__(&self) -> PyResult<String> {
        Ok(format!(
            "SheetMetadata(name='{}', typ={}, visible={})",
            self.name, self.typ, self.visible
        ))
    }

    fn __richcmp__(&self, other: &Self, op: CompareOp, py: Python<'_>) -> PyResult<Py<PyAny>> {
        match op {
            CompareOp::Eq => Ok(self
                .eq(other)
                .into_pyobject(py)
                .map_err(Into::<PyErr>::into)?
                .to_owned()
                .into_any()
                .unbind()),
            CompareOp::Ne => Ok(self
                .ne(other)
                .into_pyobject(py)
                .map_err(Into::<PyErr>::into)?
                .to_owned()
                .into_any()
                .unbind()),
            _ => Ok(py.NotImplemented()),
        }
    }
}

impl SheetMetadata {
    pub fn new(name: String, typ: SheetType, visible: SheetVisible) -> Self {
        let typ = SheetTypeEnum::from(typ);
        let visible = SheetVisibleEnum::from(visible);
        SheetMetadata { name, typ, visible }
    }
}

#[pyclass]
pub struct Hyperlink {
    #[pyo3(get)]
    range: ((u32, u32), (u32, u32)),
    #[pyo3(get)]
    target: Option<String>,
    #[pyo3(get)]
    location: Option<String>,
    #[pyo3(get)]
    displayed_text: Option<String>,
    #[pyo3(get)]
    tooltip: Option<String>,
}

#[pymethods]
impl Hyperlink {
    fn __repr__(&self) -> PyResult<String> {
        let repr_option =
            |v: &Option<String>| v.as_ref().map_or("None".to_string(), |s| format!("{s:?}"));
        Ok(format!(
            "Hyperlink(range={:?}, target={}, location={})",
            self.range,
            repr_option(&self.target),
            repr_option(&self.location)
        ))
    }
}

impl From<&calamine::Hyperlink> for Hyperlink {
    fn from(value: &calamine::Hyperlink) -> Self {
        Hyperlink {
            range: (value.range.start, value.range.end),
            target: value.target.clone(),
            location: value.location.clone(),
            displayed_text: value.displayed_text.clone(),
            tooltip: value.tooltip.clone(),
        }
    }
}

#[pyclass]
pub struct CalamineSheet {
    #[pyo3(get)]
    name: String,
    range: Arc<Range<Data>>,
    merged_cell_ranges: Option<Vec<Dimensions>>,
    workbook: Option<Py<CalamineWorkbook>>,
}

impl CalamineSheet {
    pub fn new(
        name: String,
        range: Range<Data>,
        merged_cell_ranges: Option<Vec<Dimensions>>,
        workbook: Option<Py<CalamineWorkbook>>,
    ) -> Self {
        CalamineSheet {
            name,
            range: Arc::new(range),
            merged_cell_ranges,
            workbook,
        }
    }
}

#[pymethods]
impl CalamineSheet {
    fn __repr__(&self) -> PyResult<String> {
        Ok(format!("CalamineSheet(name='{}')", self.name))
    }

    #[getter]
    fn height(&self) -> usize {
        self.range.height()
    }

    #[getter]
    fn width(&self) -> usize {
        self.range.width()
    }

    #[getter]
    fn total_height(&self) -> u32 {
        self.range.end().unwrap_or_default().0
    }

    #[getter]
    fn total_width(&self) -> u32 {
        self.range.end().unwrap_or_default().1
    }

    #[getter]
    fn start(&self) -> Option<(u32, u32)> {
        self.range.start()
    }

    #[getter]
    fn end(&self) -> Option<(u32, u32)> {
        self.range.end()
    }

    #[pyo3(signature = (skip_empty_area=true, nrows=None))]
    fn to_python(
        slf: PyRef<'_, Self>,
        skip_empty_area: bool,
        nrows: Option<u32>,
    ) -> PyResult<Bound<'_, PyList>> {
        let nrows = match nrows {
            Some(nrows) => nrows,
            None => slf.range.end().map_or(0, |end| end.0 + 1),
        };

        let range = if skip_empty_area || Some((0, 0)) == slf.range.start() {
            Arc::clone(&slf.range)
        } else if let Some(end) = slf.range.end() {
            Arc::new(slf.range.range(
                (0, 0),
                (
                    if nrows > end.0 {
                        end.0
                    } else {
                        nrows.saturating_sub(1)
                    },
                    end.1,
                ),
            ))
        } else {
            Arc::clone(&slf.range)
        };

        let py_list = PyList::empty(slf.py());

        for row in range.rows().take(nrows as usize) {
            let py_row = PyList::new(slf.py(), row.iter().map(<&Data as Into<CellValue>>::into))?;

            py_list.append(py_row)?;
        }

        Ok(py_list)
    }

    fn iter_rows(&self) -> CalamineCellIterator {
        CalamineCellIterator::from_range(Arc::clone(&self.range))
    }

    #[getter]
    fn merged_cell_ranges(slf: PyRef<'_, Self>) -> Option<Vec<MergedCellRange>> {
        slf.merged_cell_ranges
            .as_ref()
            .map(|r| r.iter().map(|d| (d.start, d.end)).collect())
    }

    #[getter]
    fn hyperlinks(&self, py: Python<'_>) -> PyResult<Option<Vec<Hyperlink>>> {
        let Some(workbook) = &self.workbook else {
            return Ok(None);
        };
        let mut workbook = workbook.bind(py).try_borrow_mut()?;
        let workbook: &mut CalamineWorkbook = &mut workbook;
        let name = &self.name;
        let hyperlinks = py.detach(|| workbook.sheet_hyperlinks(name))?;
        Ok(hyperlinks.map(|h| h.iter().map(Hyperlink::from).collect()))
    }
}

#[pyclass]
pub struct CalamineCellIterator {
    position: u32,
    start: (u32, u32),
    empty_row: Vec<CellValue>,
    iter: Rows<'static, Data>,
    #[allow(dead_code)]
    range: Arc<Range<Data>>,
}

impl CalamineCellIterator {
    fn from_range(range: Arc<Range<Data>>) -> CalamineCellIterator {
        let empty_row = (0..range.width())
            .map(|_| CellValue::String("".to_string()))
            .collect();
        CalamineCellIterator {
            empty_row,
            position: 0,
            start: range.start().unwrap_or_default(),
            iter: unsafe {
                std::mem::transmute::<
                    calamine::Rows<'_, calamine::Data>,
                    calamine::Rows<'static, calamine::Data>,
                >(range.rows())
            },
            range,
        }
    }
}

#[pymethods]
impl CalamineCellIterator {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__(mut slf: PyRefMut<'_, Self>) -> PyResult<Option<Bound<'_, PyList>>> {
        if slf.range.is_empty() {
            return Ok(None);
        }

        slf.position += 1;
        if slf.position > slf.start.0 {
            slf.iter
                .next()
                .map(|row| PyList::new(slf.py(), row.iter().map(<&Data as Into<CellValue>>::into)))
                .transpose()
        } else {
            Some(PyList::new(slf.py(), slf.empty_row.clone())).transpose()
        }
    }
}
