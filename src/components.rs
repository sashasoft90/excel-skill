//! How VBA components and Power Query queries are recorded in `workbook.json`.
//!
//! Shared by both readers — Excel automation on Windows, the workbook file elsewhere —
//! so that the two cannot drift apart in names, suffixes or key order.

use serde::Serialize;

pub const STANDARD_MODULE: i32 = 1;
pub const CLASS_MODULE: i32 = 2;
pub const FORM: i32 = 3;
pub const DOCUMENT_MODULE: i32 = 100;

#[derive(Serialize)]
pub struct VbaComponentEntry {
    pub name: String,
    #[serde(rename = "type")]
    pub component_type: String,
    pub path: String,
}

#[derive(Serialize)]
pub struct PowerQueryEntry {
    pub name: String,
    pub path: String,
}

pub fn component_type_name(component_type: i32) -> String {
    match component_type {
        STANDARD_MODULE => "standard_module".to_string(),
        CLASS_MODULE => "class_module".to_string(),
        FORM => "form".to_string(),
        DOCUMENT_MODULE => "document_module".to_string(),
        other => format!("unknown:{other}"),
    }
}

pub fn component_suffix(component_type: i32) -> &'static str {
    match component_type {
        STANDARD_MODULE => ".bas",
        CLASS_MODULE => ".cls",
        FORM => ".frm",
        DOCUMENT_MODULE => ".cls",
        _ => ".txt",
    }
}
