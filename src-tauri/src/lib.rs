mod workbook_io;
mod recent_files;
mod pdf_folder;
mod google_sheets;
mod local_excel_pdf;

#[cfg(feature = "desktop")]
mod desktop;

#[cfg(feature = "desktop")]
pub use desktop::run;
