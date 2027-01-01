use calamine::{Error as CalamineCrateError, OdsError, XlsError, XlsbError, XlsxError};
use pyo3::exceptions::{PyException, PyIOError};
use pyo3::{create_exception, PyErr};

#[derive(Debug)]
pub enum Error {
    Calamine(CalamineCrateError),
    CellLimitExceeded(u64),
    CellLimitNotSupported,
    HyperlinksNotSupported,
    HyperlinksNotLoaded,
    MergedCellsNotSupported,
    MergedCellsNotLoaded,
    TablesNotSupported,
    TablesNotLoaded,
    WorkbookClosed,
}

create_exception!(python_calamine, CalamineError, PyException);
create_exception!(python_calamine, CellLimitExceeded, CalamineError);
create_exception!(python_calamine, CellLimitNotSupported, CalamineError);
create_exception!(python_calamine, HyperlinksNotSupported, CalamineError);
create_exception!(python_calamine, HyperlinksNotLoaded, CalamineError);
create_exception!(python_calamine, MergedCellsNotSupported, CalamineError);
create_exception!(python_calamine, MergedCellsNotLoaded, CalamineError);
create_exception!(python_calamine, PasswordError, CalamineError);
create_exception!(python_calamine, WorksheetNotFound, CalamineError);
create_exception!(python_calamine, XmlError, CalamineError);
create_exception!(python_calamine, ZipError, CalamineError);
create_exception!(python_calamine, WorkbookClosed, CalamineError);
create_exception!(python_calamine, TablesNotSupported, CalamineError);
create_exception!(python_calamine, TablesNotLoaded, CalamineError);
create_exception!(python_calamine, TableNotFound, CalamineError);

impl From<Error> for PyErr {
    fn from(val: Error) -> Self {
        match val {
            Error::Calamine(calamine_error) => match calamine_error {
                CalamineCrateError::Io(err) => PyIOError::new_err(err.to_string()),
                CalamineCrateError::Ods(ref err) => match err {
                    OdsError::Io(error) => PyIOError::new_err(error.to_string()),
                    OdsError::Zip(error) => ZipError::new_err(error.to_string()),
                    OdsError::Xml(error) => XmlError::new_err(error.to_string()),
                    OdsError::XmlAttr(error) => XmlError::new_err(error.to_string()),
                    OdsError::Password => PasswordError::new_err(err.to_string()),
                    OdsError::WorksheetNotFound(error) => {
                        WorksheetNotFound::new_err(error.to_string())
                    }
                    _ => CalamineError::new_err(err.to_string()),
                },
                CalamineCrateError::Xls(ref err) => match err {
                    XlsError::Io(error) => PyIOError::new_err(error.to_string()),
                    XlsError::Password => PasswordError::new_err(err.to_string()),
                    XlsError::WorksheetNotFound(error) => {
                        WorksheetNotFound::new_err(error.to_string())
                    }
                    _ => CalamineError::new_err(err.to_string()),
                },
                CalamineCrateError::Xlsx(ref err) => match err {
                    XlsxError::Io(error) => PyIOError::new_err(error.to_string()),
                    XlsxError::Zip(error) => ZipError::new_err(error.to_string()),
                    XlsxError::Xml(error) => XmlError::new_err(error.to_string()),
                    XlsxError::XmlAttr(error) => XmlError::new_err(error.to_string()),
                    XlsxError::XmlEof(error) => XmlError::new_err(error.to_string()),
                    XlsxError::Password => PasswordError::new_err(err.to_string()),
                    XlsxError::TableNotFound(error) => TableNotFound::new_err(error.to_string()),
                    XlsxError::WorksheetNotFound(error) => {
                        WorksheetNotFound::new_err(error.to_string())
                    }
                    _ => CalamineError::new_err(err.to_string()),
                },
                CalamineCrateError::Xlsb(ref err) => match err {
                    XlsbError::Io(error) => PyIOError::new_err(error.to_string()),
                    XlsbError::Zip(error) => ZipError::new_err(error.to_string()),
                    XlsbError::Xml(error) => XmlError::new_err(error.to_string()),
                    XlsbError::XmlAttr(error) => XmlError::new_err(error.to_string()),
                    XlsbError::Password => PasswordError::new_err(err.to_string()),
                    XlsbError::WorksheetNotFound(error) => {
                        WorksheetNotFound::new_err(error.to_string())
                    }
                    _ => CalamineError::new_err(err.to_string()),
                },
                _ => CalamineError::new_err(calamine_error.to_string()),
            },
            Error::CellLimitExceeded(max_cells) => CellLimitExceeded::new_err(format!(
                "The worksheet exceeds the limit of max_cells={max_cells}.",
            )),
            Error::CellLimitNotSupported => CellLimitNotSupported::new_err(
                "Limiting worksheet cells with max_cells is only supported for XLSX workbooks.",
            ),
            Error::HyperlinksNotSupported => HyperlinksNotSupported::new_err(
                "Reading worksheet hyperlinks is only supported for XLSX workbooks.",
            ),
            Error::HyperlinksNotLoaded => HyperlinksNotLoaded::new_err(
                "Hyperlinks were not loaded. Get the sheet with load_hyperlinks=True.",
            ),
            Error::MergedCellsNotSupported => MergedCellsNotSupported::new_err(
                "Reading merged cell ranges is not supported for ODS workbooks.",
            ),
            Error::MergedCellsNotLoaded => MergedCellsNotLoaded::new_err(
                "Merged cell ranges were not loaded. Get the sheet with load_merged_cells=True.",
            ),
            Error::WorkbookClosed => WorkbookClosed::new_err("".to_string()),
            Error::TablesNotLoaded => TablesNotLoaded::new_err("".to_string()),
            Error::TablesNotSupported => TablesNotSupported::new_err("".to_string()),
        }
    }
}
