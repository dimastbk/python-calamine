use std::fmt::Display;
use std::sync::Arc;

use calamine::{Data, Dimensions, Range, Rows, SheetType, SheetVisible};
use pyo3::class::basic::CompareOp;
use pyo3::prelude::*;
use pyo3::types::PyList;

use crate::{CellValue, Error};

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

type CellRange = ((u32, u32), (u32, u32));

#[pyclass(eq, frozen, get_all, module = "python_calamine")]
#[derive(PartialEq)]
pub struct Hyperlink {
    range: CellRange,
    target: Option<String>,
    location: Option<String>,
    displayed_text: Option<String>,
    tooltip: Option<String>,
}

#[pymethods]
impl Hyperlink {
    fn __repr__(&self, py: Python<'_>) -> PyResult<String> {
        let target = self.target.as_deref().into_pyobject(py)?.repr()?;
        let location = self.location.as_deref().into_pyobject(py)?.repr()?;
        Ok(format!(
            "Hyperlink(range={:?}, target={target}, location={location})",
            self.range
        ))
    }
}

impl From<&calamine::Hyperlink> for Hyperlink {
    fn from(link: &calamine::Hyperlink) -> Self {
        Self {
            range: (link.range.start, link.range.end),
            target: link.target.clone(),
            location: link.location.clone(),
            displayed_text: link.displayed_text.clone(),
            tooltip: link.tooltip.clone(),
        }
    }
}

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

pub(super) enum LoadState<T> {
    NotSupported,
    NotLoaded,
    Loaded(T),
}

#[pyclass]
pub struct CalamineSheet {
    #[pyo3(get)]
    name: String,
    range: Arc<Range<Data>>,
    merged_cells: LoadState<Vec<Dimensions>>,
    hyperlinks: LoadState<Vec<calamine::Hyperlink>>,
}

impl CalamineSheet {
    pub(super) fn new(
        name: String,
        range: Range<Data>,
        merged_cells: LoadState<Vec<Dimensions>>,
        hyperlinks: LoadState<Vec<calamine::Hyperlink>>,
    ) -> Self {
        CalamineSheet {
            name,
            range: Arc::new(range),
            merged_cells,
            hyperlinks,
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

    #[pyo3(signature = (skip_empty_area=true, nrows=None, *, preserve_errors=false, empty_as_none=false))]
    fn to_python(
        slf: PyRef<'_, Self>,
        skip_empty_area: bool,
        nrows: Option<u32>,
        preserve_errors: bool,
        empty_as_none: bool,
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
            py_list.append(CellValue::row(
                slf.py(),
                row.iter(),
                preserve_errors,
                empty_as_none,
            )?)?;
        }

        Ok(py_list)
    }

    #[pyo3(signature = (*, preserve_errors=false, empty_as_none=false))]
    fn iter_rows(&self, preserve_errors: bool, empty_as_none: bool) -> CalamineCellIterator {
        CalamineCellIterator::from_range(Arc::clone(&self.range), preserve_errors, empty_as_none)
    }

    #[getter]
    fn merged_cell_ranges(&self) -> PyResult<Vec<CellRange>> {
        match &self.merged_cells {
            LoadState::NotSupported => Err(Error::MergedCellsNotSupported.into()),
            LoadState::NotLoaded => Err(Error::MergedCellsNotLoaded.into()),
            LoadState::Loaded(ranges) => Ok(ranges.iter().map(|d| (d.start, d.end)).collect()),
        }
    }

    #[getter]
    fn hyperlinks(&self) -> PyResult<Vec<Hyperlink>> {
        match &self.hyperlinks {
            LoadState::NotSupported => Err(Error::HyperlinksNotSupported.into()),
            LoadState::NotLoaded => Err(Error::HyperlinksNotLoaded.into()),
            LoadState::Loaded(links) => Ok(links.iter().map(Hyperlink::from).collect()),
        }
    }
}

#[pyclass]
pub struct CalamineCellIterator {
    position: u32,
    preserve_errors: bool,
    empty_as_none: bool,
    start: (u32, u32),
    iter: Rows<'static, Data>,
    #[allow(dead_code)]
    range: Arc<Range<Data>>,
}

impl CalamineCellIterator {
    fn from_range(
        range: Arc<Range<Data>>,
        preserve_errors: bool,
        empty_as_none: bool,
    ) -> CalamineCellIterator {
        CalamineCellIterator {
            position: 0,
            preserve_errors,
            empty_as_none,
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
                .map(|row| {
                    CellValue::row(slf.py(), row.iter(), slf.preserve_errors, slf.empty_as_none)
                })
                .transpose()
        } else {
            let padding = std::iter::repeat_n(&Data::Empty, slf.range.width());
            CellValue::row(slf.py(), padding, slf.preserve_errors, slf.empty_as_none).map(Some)
        }
    }
}
