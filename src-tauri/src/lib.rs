mod workbook_io;
mod recent_files;
mod gsheet_model;
#[cfg(any(feature = "desktop", test))]
mod gsheet_grid;
mod google_auth;
mod pdf_folder;
#[cfg(any(feature = "desktop", test))]
mod document_pair;

#[cfg(feature = "desktop")]
mod google_sheets;

#[cfg(feature = "desktop")]
mod desktop;

#[cfg(feature = "desktop")]
pub use desktop::run;
