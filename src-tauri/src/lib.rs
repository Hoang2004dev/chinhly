mod workbook_io;
mod recent_files;
mod gsheet_model;
#[cfg(any(feature = "desktop", test))]
mod gsheet_grid;
#[cfg(any(feature = "desktop", test))]
mod gsheet_catalog;
mod google_auth;
mod local_excel_pdf;
mod pdf_folder;
mod pdf_progress;

#[cfg(feature = "desktop")]
mod google_sheets;

#[cfg(feature = "desktop")]
mod desktop;

#[cfg(feature = "desktop")]
pub use desktop::run;
