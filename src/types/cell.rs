use calamine::{CellErrorType as ErrorType, Data, DataType};
use chrono::Datelike;
use pyo3::prelude::*;
use pyo3::types::PyList;

/// https://docs.python.org/3/library/datetime.html#constants
/// The smallest year number allowed in a date or datetime object. MINYEAR is 1.
const MINYEAR: i32 = 1;

/// The largest year number allowed in a date or datetime object. MAXYEAR is 9999.
const MAXYEAR: i32 = 9999;

/// https://docs.python.org/3/library/datetime.html#datetime.timedelta.max
/// The largest number of days allowed in a timedelta object.
const MAXDAYS: i64 = 999_999_999;

#[pyclass(eq, frozen, from_py_object)]
#[derive(Clone, Debug, PartialEq)]
pub enum CellErrorType {
    Div0,
    NA,
    Name,
    Null,
    Num,
    Ref,
    Value,
    GettingData,
    Spill,
    Calc,
    Blocked,
    Unknown,
    Field,
    Connect,
    Busy,
    Python,
    Other,
}

#[pyclass(eq, frozen, get_all, module = "python_calamine")]
#[derive(Clone, Debug, PartialEq)]
pub struct CellError {
    r#type: CellErrorType,
    value: String,
}

#[pymethods]
impl CellError {
    #[new]
    fn new(r#type: CellErrorType, value: String) -> Self {
        Self { r#type, value }
    }

    fn __str__(&self) -> &str {
        &self.value
    }

    fn __repr__(&self, py: Python<'_>) -> PyResult<String> {
        let value = self.value.as_str().into_pyobject(py)?.repr()?;
        Ok(format!(
            "CellError(type=CellErrorType.{:?}, value={value})",
            self.r#type
        ))
    }
}

impl From<&ErrorType> for CellError {
    fn from(error: &ErrorType) -> Self {
        let typ = match error {
            ErrorType::Div0 => CellErrorType::Div0,
            ErrorType::NA => CellErrorType::NA,
            ErrorType::Name => CellErrorType::Name,
            ErrorType::Null => CellErrorType::Null,
            ErrorType::Num => CellErrorType::Num,
            ErrorType::Ref => CellErrorType::Ref,
            ErrorType::Value => CellErrorType::Value,
            ErrorType::GettingData => CellErrorType::GettingData,
            ErrorType::Spill => CellErrorType::Spill,
            ErrorType::Calc => CellErrorType::Calc,
            ErrorType::Blocked => CellErrorType::Blocked,
            ErrorType::Unknown => CellErrorType::Unknown,
            ErrorType::Field => CellErrorType::Field,
            ErrorType::Connect => CellErrorType::Connect,
            ErrorType::Busy => CellErrorType::Busy,
            ErrorType::Python => CellErrorType::Python,
            _ => CellErrorType::Other,
        };
        Self::new(typ, error.to_string())
    }
}

#[derive(Debug, Clone)]
pub enum CellValue {
    Int(i64),
    Float(f64),
    String(String),
    Time(chrono::NaiveTime),
    Date(chrono::NaiveDate),
    DateTime(chrono::NaiveDateTime),
    Timedelta(chrono::Duration),
    Bool(bool),
    Error(CellError),
    Empty,
}

fn check_year_range<DT: Datelike>(value: DT) -> Option<DT> {
    if value.year() < MINYEAR || value.year() > MAXYEAR {
        None
    } else {
        Some(value)
    }
}

fn check_timedelta_range(value: chrono::Duration) -> Option<chrono::Duration> {
    if value < chrono::Duration::days(-MAXDAYS) || value >= chrono::Duration::days(MAXDAYS + 1) {
        None
    } else {
        Some(value)
    }
}

impl<'py> IntoPyObject<'py> for CellValue {
    type Target = PyAny;
    type Output = Bound<'py, Self::Target>;
    type Error = PyErr;

    fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
        match self {
            CellValue::Int(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::Float(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::String(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::Bool(v) => Ok(v.into_pyobject(py)?.to_owned().into_any()),
            CellValue::Time(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::Date(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::DateTime(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::Timedelta(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::Error(v) => Ok(v.into_pyobject(py)?.into_any()),
            CellValue::Empty => Ok("".into_pyobject(py)?.into_any()),
        }
    }
}

impl CellValue {
    pub fn row<'py, 'a>(
        py: Python<'py>,
        row: impl ExactSizeIterator<Item = &'a Data>,
        preserve_errors: bool,
        empty_as_none: bool,
    ) -> PyResult<Bound<'py, PyList>> {
        PyList::new(
            py,
            row.map(|cell| {
                // Suppressed errors also become CellValue::Empty during conversion.
                if empty_as_none && matches!(cell, Data::Empty) {
                    None
                } else {
                    Some(Self::from_cell(cell, preserve_errors))
                }
            }),
        )
    }

    fn from_cell(value: &Data, preserve_errors: bool) -> Self {
        if value.is_int() {
            value
                .get_int()
                .map(CellValue::Int)
                .unwrap_or(CellValue::Empty)
        } else if value.is_float() {
            value
                .get_float()
                .map(CellValue::Float)
                .unwrap_or(CellValue::Empty)
        } else if value.is_string() {
            value
                .get_string()
                .map(|s| CellValue::String(s.to_owned()))
                .unwrap_or(CellValue::Empty)
        } else if value.is_datetime() {
            let dt = value.get_datetime().unwrap();
            let v = dt.as_f64();
            if dt.is_duration() {
                value
                    .as_duration()
                    .and_then(check_timedelta_range)
                    .map(CellValue::Timedelta)
            } else if v < 1.0 {
                value.as_time().map(CellValue::Time)
            } else if v == (v as u64) as f64 {
                value
                    .as_date()
                    .and_then(check_year_range)
                    .map(CellValue::Date)
            } else {
                value
                    .as_datetime()
                    .and_then(check_year_range)
                    .map(CellValue::DateTime)
            }
            .unwrap_or(CellValue::Float(v))
        } else if value.is_datetime_iso() {
            let v = value.get_datetime_iso().unwrap();
            if v.contains('T') {
                value
                    .as_datetime()
                    .and_then(check_year_range)
                    .map(CellValue::DateTime)
            } else if v.contains(':') {
                value.as_time().map(CellValue::Time)
            } else {
                value
                    .as_date()
                    .and_then(check_year_range)
                    .map(CellValue::Date)
            }
            .unwrap_or(CellValue::String(v.to_owned()))
        } else if value.is_duration_iso() {
            value.as_time().map(CellValue::Time).unwrap_or(
                value
                    .get_duration_iso()
                    .map(|s| CellValue::String(s.to_owned()))
                    .unwrap_or(CellValue::Empty),
            )
        } else if value.is_bool() {
            value
                .get_bool()
                .map(CellValue::Bool)
                .unwrap_or(CellValue::Empty)
        } else if let Data::Error(error) = value {
            if preserve_errors {
                Self::Error(error.into())
            } else {
                Self::Empty
            }
        } else {
            CellValue::Empty
        }
    }
}
