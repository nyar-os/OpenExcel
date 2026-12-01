//! OpenExcel workbook model and engine surface.
//!
//! The crate owns the editable project model, the XLSX/CSV importers, the XLSX
//! writer, the inspection rules, the SVG grid renderer and the process-wide
//! handle store. Bindings (Node-API, WebView, CLI) only map arguments onto the
//! functions below.

#![deny(missing_docs)]

mod csv;
mod error;
mod eval;
mod inspect;
#[doc(hidden)]
pub mod model;
mod pdf;
mod reference;
mod render;
mod shift;
#[doc(hidden)]
pub mod store;
mod structure;
#[doc(hidden)]
pub mod xlsx;

use std::{
    fs,
    path::{Path, PathBuf},
};

use boost_fs::{OverwritePolicy, PublishOptions, publish_bytes_with_options};
use document_spreadsheet_formula::error::params::ObjectKind;
use serde_json::{Map, Value, json};

pub use error::{ArgumentReason, FormatInvalidReason, IoFailureReason, IoWriteReason, ServiceError};

use model::{CellRange, CellValue, NamedRange, PROJECT_FORMAT, PROJECT_VERSION, Project, Sheet, SheetColumn, SheetRow};

/// Workbook formats the product classifies.
pub const WORKBOOK_FORMATS: &[&str] = &["xlsx", "xlsm", "xltx", "xls", "csv", "tsv", "ods", "json", "xml", "pdf"];

/// Inspection rules exposed by [`inspect`].
pub const INSPECT_CHECKS: &[&str] = inspect::CHECKS;

/// Render targets the studio exposes.
pub const RENDER_FORMATS: &[&str] = &["svg", "png", "pdf"];

/// Export targets the SDK exposes.
pub const EXPORT_TARGETS: &[&str] = &["xlsx", "xlsm", "csv", "tsv", "json", "html", "pdf"];

/// What this build can actually do.
///
/// The matrix reports the wired subset instead of treating an extension or a
/// method name as a capability.
pub fn capabilities() -> Value {
    let mut formats = Map::new();
    for format in WORKBOOK_FORMATS {
        let entry = match *format {
            "xlsx" => format_entry("supported", "supported", "supported", "supported"),
            "xlsm" => format_entry("supported", "supported", "unsupported", "supported"),
            "csv" | "tsv" => format_entry("supported", "supported", "supported", "supported"),
            "json" => format_entry("unsupported", "unsupported", "supported", "unsupported"),
            _ => format_entry("unsupported", "unsupported", "unsupported", "unsupported"),
        };
        formats.insert((*format).to_owned(), entry);
    }

    let checks =
        INSPECT_CHECKS.iter().map(|check| ((*check).to_owned(), Value::String("supported".to_owned()))).collect::<Map<_, _>>();
    json!({
        "engine": { "package": env!("CARGO_PKG_NAME"), "version": env!("CARGO_PKG_VERSION") },
        "project": "supported",
        "formats": Value::Object(formats),
        "checks": Value::Object(checks),
        "formulas": {
            "functions": eval::supported_functions(),
            "unsupportedBehavior": "preserve-cached",
        },
        "renderers": {
            "svg": "supported",
            "png": "unsupported",
            "pdf": "unsupported",
        },
        "exportTargets": {
            "xlsx": "supported",
            "xlsm": "unsupported",
            "csv": "supported",
            "tsv": "supported",
            "json": "supported",
            "html": "supported",
            "pdf": "partial",
        },
        // `partial` targets list what their projection approximates or drops.
        "exportLimits": {
            "pdf": ["style-approximated", "no-images"],
        },
    })
}

fn format_entry(import: &str, edit: &str, export: &str, inspect: &str) -> Value {
    json!({
        "import": import,
        "edit": edit,
        "export": export,
        "inspect": inspect,
        "lossCodes": [],
    })
}

/// Creates an empty workbook with one `Sheet1`.
pub fn create(request: &Value) -> Result<Value, ServiceError> {
    let title =
        request.get("title").and_then(Value::as_str).map(str::trim).filter(|title| !title.is_empty()).unwrap_or("Workbook");
    if let Some(template) = request.get("template").and_then(Value::as_str).filter(|template| !template.trim().is_empty())
        && !template.eq_ignore_ascii_case("blank")
    {
        return Err(ServiceError::template_unavailable(template));
    }
    let mut project = Project::blank(title);
    eval::recalculate(&mut project);
    let handle = store::insert(project, None);
    Ok(json!({ "handle": handle, "workbook": store::with(handle, |entry| summary_json(handle, entry))? }))
}

/// Opens a workbook project or a supported spreadsheet file.
pub fn open(path: &Path) -> Result<Value, ServiceError> {
    let bytes = fs::read(path).map_err(|error| ServiceError::io_read(path, error))?;
    let extension = path.extension().and_then(|extension| extension.to_str()).map(str::to_ascii_lowercase).unwrap_or_default();
    let title = path.file_stem().and_then(|stem| stem.to_str()).unwrap_or("Workbook").to_owned();
    let mut project = match extension.as_str() {
        "oexcel" => read_project_json(&bytes)?,
        "xlsx" | "xlsm" => xlsx::read_project(&path.display().to_string(), &bytes, title)?,
        "csv" | "tsv" => {
            let text =
                String::from_utf8(bytes).map_err(|_| ServiceError::invalid(&extension, FormatInvalidReason::NotUtf8))?;
            csv::project_from_csv(title, &text, if extension == "tsv" { '\t' } else { ',' })
        }
        "" => return Err(ServiceError::unsupported("unknown")),
        other => return Err(ServiceError::unsupported(other)),
    };
    eval::recalculate(&mut project);
    let handle = store::insert(project, Some(path.to_path_buf()));
    Ok(json!({ "handle": handle, "workbook": store::with(handle, |entry| summary_json(handle, entry))? }))
}

fn read_project_json(bytes: &[u8]) -> Result<Project, ServiceError> {
    let mut project: Project = serde_json::from_slice(bytes)
        .map_err(|error| ServiceError::invalid("oexcel", FormatInvalidReason::cannot_parse(error.to_string())))?;
    if project.format != PROJECT_FORMAT {
        return Err(ServiceError::invalid("oexcel", FormatInvalidReason::unexpected_tag(project.format.clone())));
    }
    if project.version != PROJECT_VERSION {
        return Err(ServiceError::invalid(
            "oexcel",
            FormatInvalidReason::UnsupportedVersion { version: u64::from(project.version) },
        ));
    }
    project.normalize();
    Ok(project)
}

/// Writes one open workbook to a project path through a temporary file.
pub fn save(handle: u64, path: &Path, overwrite: bool) -> Result<Value, ServiceError> {
    let (project, revision) = store::with(handle, |entry| (entry.project.clone(), entry.revision))?;
    let mut bytes = serde_json::to_vec_pretty(&project)
        .map_err(|error| ServiceError::invalid("oexcel", FormatInvalidReason::cannot_serialize(error.to_string())))?;
    bytes.push(b'\n');
    write_file(path, &bytes, overwrite)?;
    store::with_mut(handle, |entry| entry.path = Some(path.to_path_buf()))?;
    Ok(json!({
        "target": path.display().to_string(),
        "revision": revision,
        "sheets": project.sheets.len(),
        "bytes": bytes.len(),
    }))
}

/// Returns the summary of one open workbook.
pub fn summary(handle: u64) -> Result<Value, ServiceError> {
    store::with(handle, |entry| summary_json(handle, entry))
}

fn summary_json(handle: u64, entry: &store::Entry) -> Value {
    json!({
        "id": format!("workbook-{handle}"),
        "revision": entry.revision,
        "title": entry.project.title,
        "sheets": entry.project.sheets.iter().map(|sheet| json!({
            "id": sheet.id,
            "index": sheet.index,
            "name": sheet.name,
            "hidden": !sheet.visibility.is_visible(),
            "cells": sheet.non_empty_cells(),
            "autoFilter": sheet.auto_filter.as_ref().map(CellRange::reference),
        })).collect::<Vec<_>>(),
        "names": entry.project.names.iter().map(|named| json!({
            "name": named.name,
            "sheet": entry.project.sheet(&named.sheet).map(|sheet| sheet.name.clone()).unwrap_or_default(),
            "range": named.range.reference(),
        })).collect::<Vec<_>>(),
        "cells": entry.project.cell_count(),
    })
}

/// Runs the requested rule checks.
pub fn inspect(handle: u64, checks: Option<Vec<String>>) -> Result<Value, ServiceError> {
    store::with(handle, |entry| inspect::run(&entry.project, entry.revision, checks.as_deref()))?
}

/// Writes one open workbook to an export target.
pub fn export(handle: u64, format: &str, target: &Path, overwrite: bool) -> Result<Value, ServiceError> {
    let (project, revision) = store::with(handle, |entry| (entry.project.clone(), entry.revision))?;
    // Export always projects freshly evaluated values, never a stale cache.
    let mut project = project;
    eval::recalculate(&mut project);
    let format = format.trim().to_ascii_lowercase();
    let (bytes, losses, editable) = match format.as_str() {
        "csv" => {
            (csv::write(primary_sheet(&project)?, ',').into_bytes(), skipped_sheets(&project, "export.csv.sheet-skipped"), true)
        }
        "tsv" => (
            csv::write(primary_sheet(&project)?, '\t').into_bytes(),
            skipped_sheets(&project, "export.tsv.sheet-skipped"),
            true,
        ),
        "json" => (
            serde_json::to_vec_pretty(&json_projection(&project))
                .map_err(|error| ServiceError::invalid("json", FormatInvalidReason::cannot_serialize(error.to_string())))?,
            Vec::new(),
            false,
        ),
        "html" => (html_projection(&project).into_bytes(), skipped_sheets(&project, "export.html.sheet-skipped"), false),
        "pdf" => (
            pdf::write(&project),
            vec![
                json!({
                    "code": "export.pdf.style-approximated",
                    "severity": "warning",
                    "message": "the PDF projection approximates column widths, fonts and fills",
                }),
                json!({
                    "code": "export.pdf.no-images",
                    "severity": "warning",
                    "message": "the project model carries no images, so the PDF has none",
                }),
            ],
            false,
        ),
        "xlsx" => {
            let bytes = xlsx::write_package(&project)?;
            verify_xlsx(&project, &bytes)?;
            (bytes, Vec::new(), true)
        }
        "xlsm" => return Err(ServiceError::unsupported(&format)),
        other => return Err(ServiceError::unsupported(other)),
    };
    write_file(target, &bytes, overwrite)?;
    Ok(json!({
        "revision": revision,
        "format": format,
        "target": target.display().to_string(),
        "losses": losses,
        "editable": editable,
    }))
}

fn primary_sheet(project: &Project) -> Result<&Sheet, ServiceError> {
    project.primary_sheet().ok_or_else(ServiceError::no_sheet)
}

fn skipped_sheets(project: &Project, code: &str) -> Vec<Value> {
    let primary = project.primary_sheet().map(|sheet| sheet.id.as_str()).unwrap_or_default();
    project
        .sheets
        .iter()
        .filter(|sheet| sheet.id != primary)
        .map(|sheet| {
            json!({
                "code": code,
                "severity": "warning",
                "sheetId": sheet.id,
                "message": format!("sheet `{}` was not written; this target holds one sheet", sheet.name),
            })
        })
        .collect()
}

fn json_projection(project: &Project) -> Value {
    json!({
        "sheets": project.sheets.iter().map(|sheet| json!({
            "name": sheet.name,
            "cells": sheet.cells.iter().filter(|cell| !cell.is_empty()).map(|cell| json!({
                "address": cell.reference,
                "value": primitive(&eval::value_of(cell)),
                "formula": cell.formula,
            })).collect::<Vec<_>>(),
        })).collect::<Vec<_>>(),
    })
}

/// Reads one cell of an open workbook with its evaluated value.
pub fn cell(handle: u64, request: &Value) -> Result<Value, ServiceError> {
    store::with(handle, |entry| -> Result<Value, ServiceError> {
        let key = request.get("sheet").and_then(Value::as_str).unwrap_or("");
        let sheet = if key.is_empty() { entry.project.primary_sheet() } else { entry.project.sheet(key) }
            .ok_or_else(|| missing_sheet(key))?;
        let address = request.get("address").and_then(Value::as_str).unwrap_or("").trim();
        let (row, column) = reference::parse_reference(address)
            .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(address, "an A1 cell reference")))?;
        Ok(match sheet.cell(row, column) {
            Some(cell) => json!({
                "sheet": sheet.name,
                "address": cell.reference,
                "kind": cell_kind(cell),
                "formula": cell.formula,
                "value": primitive(&eval::value_of(cell)),
                "cached": cell.cached.as_ref().map(primitive).unwrap_or(Value::Null),
                "computedState": cell.computed_state,
            }),
            None => json!({
                "sheet": sheet.name,
                "address": reference::format_reference(row, column),
                "kind": "empty",
                "formula": Value::Null,
                "value": Value::Null,
                "cached": Value::Null,
                "computedState": Value::Null,
            }),
        })
    })?
}

fn cell_kind(cell: &model::Cell) -> &'static str {
    if cell.formula.is_some() {
        return "formula";
    }
    match cell.value {
        CellValue::Text { .. } => "text",
        CellValue::Number { .. } => "number",
        CellValue::Bool { .. } => "boolean",
        CellValue::Error { .. } => "error",
        CellValue::Empty => "empty",
    }
}

/// Reads a rectangle of cells with their evaluated values, row by row.
pub fn range(handle: u64, request: &Value) -> Result<Value, ServiceError> {
    store::with(handle, |entry| -> Result<Value, ServiceError> {
        let key = request.get("sheet").and_then(Value::as_str).unwrap_or("");
        let sheet = if key.is_empty() { entry.project.primary_sheet() } else { entry.project.sheet(key) }
            .ok_or_else(|| missing_sheet(key))?;
        let text = request.get("range").and_then(Value::as_str).unwrap_or("");
        let range = reference::parse_range(text)
            .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(text, "an A1 range such as `A1:C4`")))?;
        if u64::from(range.rows()) * u64::from(range.columns()) > 100_000 {
            return Err(ServiceError::argument(ArgumentReason::too_large("the requested range")));
        }
        let rows = (range.start_row..=range.end_row)
            .map(|row| {
                (range.start_column..=range.end_column)
                    .map(|column| {
                        let address = reference::format_reference(row, column);
                        match sheet.cell(row, column) {
                            Some(cell) => json!({
                                "address": address,
                                "value": primitive(&eval::value_of(cell)),
                                "formula": cell.formula,
                            }),
                            None => json!({ "address": address, "value": Value::Null, "formula": Value::Null }),
                        }
                    })
                    .collect::<Vec<_>>()
            })
            .collect::<Vec<_>>();
        Ok(json!({ "sheet": sheet.name, "range": range.reference(), "rows": rows }))
    })?
}

/// Searches evaluated values and formula sources of one open workbook.
///
/// Returns at most [`MAX_FIND_HITS`] hits with character offsets into the
/// matched field, plus `truncated` when the cap was reached.
pub fn find(handle: u64, request: &Value) -> Result<Value, ServiceError> {
    store::with(handle, |entry| -> Result<Value, ServiceError> {
        let query = request
            .get("query")
            .and_then(Value::as_str)
            .filter(|query| !query.is_empty())
            .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("find", "query")))?;
        let options = request.get("options");
        let match_case = options.and_then(|options| options.get("matchCase")).and_then(Value::as_bool).unwrap_or(false);
        let search_formulas = options.and_then(|options| options.get("formulas")).and_then(Value::as_bool).unwrap_or(true);
        let search_values = options.and_then(|options| options.get("values")).and_then(Value::as_bool).unwrap_or(true);
        let key = request.get("sheet").and_then(Value::as_str).unwrap_or("");
        let sheets: Vec<usize> = if key.is_empty() {
            (0..entry.project.sheets.len()).collect()
        }
        else {
            vec![entry.project.sheet_index(key).ok_or_else(|| missing_sheet(key))?]
        };

        let mut hits: Vec<Value> = Vec::new();
        'sheets: for sheet_index in sheets {
            let sheet = &entry.project.sheets[sheet_index];
            for cell in &sheet.cells {
                if search_values {
                    let text = eval::value_of(cell).display_text();
                    for (start, end) in occurrence_spans(&text, query, match_case) {
                        if hits.len() >= MAX_FIND_HITS {
                            break 'sheets;
                        }
                        hits.push(json!({
                            "sheet": sheet.name,
                            "address": cell.reference,
                            "field": "value",
                            "start": start,
                            "end": end,
                            "text": slice_chars(&text, start, end),
                        }));
                    }
                }
                if search_formulas && let Some(formula) = &cell.formula {
                    for (start, end) in occurrence_spans(formula, query, match_case) {
                        if hits.len() >= MAX_FIND_HITS {
                            break 'sheets;
                        }
                        hits.push(json!({
                            "sheet": sheet.name,
                            "address": cell.reference,
                            "field": "formula",
                            "start": start,
                            "end": end,
                            "text": slice_chars(formula, start, end),
                        }));
                    }
                }
            }
        }
        Ok(json!({ "hits": hits, "truncated": hits.len() >= MAX_FIND_HITS }))
    })?
}

/// Upper bound on the hits one `find` request returns.
const MAX_FIND_HITS: usize = 500;

fn occurrence_spans(text: &str, query: &str, match_case: bool) -> Vec<(usize, usize)> {
    let haystack: Vec<char> = text.chars().collect();
    let needle: Vec<char> = query.chars().collect();
    let mut spans = Vec::new();
    if needle.is_empty() {
        return spans;
    }
    let mut index = 0usize;
    while index + needle.len() <= haystack.len() {
        if haystack[index..index + needle.len()]
            .iter()
            .zip(&needle)
            .all(|(left, right)| char_matches(*left, *right, match_case))
        {
            spans.push((index, index + needle.len()));
            index += needle.len();
        }
        else {
            index += 1;
        }
    }
    spans
}

fn slice_chars(text: &str, start: usize, end: usize) -> String {
    text.chars().skip(start).take(end.saturating_sub(start)).collect()
}

/// Recomputes every formula of one open workbook.
pub fn recalculate(handle: u64) -> Result<Value, ServiceError> {
    store::with_mut(handle, |entry| {
        let changed = eval::recalculate(&mut entry.project);
        if changed > 0 {
            entry.revision += 1;
        }
        json!({ "revision": entry.revision, "changed": changed })
    })
}

fn primitive(value: &CellValue) -> Value {
    match value {
        CellValue::Text { text } => Value::String(text.clone()),
        CellValue::Number { number } => number_json(*number),
        CellValue::Bool { value } => Value::Bool(*value),
        CellValue::Error { code } => Value::String(code.clone()),
        CellValue::Empty => Value::Null,
    }
}

/// Projects a number so whole values lose their `.0`, matching CSV and XLSX.
fn number_json(number: f64) -> Value {
    if number.fract() == 0.0 && number.abs() <= 9_007_199_254_740_992.0 {
        Value::Number(serde_json::Number::from(number as i64))
    }
    else {
        serde_json::Number::from_f64(number).map(Value::Number).unwrap_or(Value::Null)
    }
}

fn html_projection(project: &Project) -> String {
    let sheet = project.primary_sheet();
    let mut html = String::new();
    html.push_str("<!doctype html><html><head><meta charset=\"utf-8\"><title>");
    html.push_str(&escape_html(&project.title));
    html.push_str("</title><style>body{font-family:Segoe UI,Arial,sans-serif}table{border-collapse:collapse}td{border:1px solid #d0d5dd;padding:2px 6px;font-size:13px;vertical-align:top}</style></head><body><table>");
    if let Some(sheet) = sheet
        && let Some(bounds) = sheet.actual_range()
    {
        html.push_str("<colgroup>");
        for column in 1..=bounds.end_column {
            html.push_str(&format!(
                "<col style=\"width:{:.0}px\">",
                (sheet.column_width(column) * 7.0 + 5.0).clamp(24.0, 400.0)
            ));
        }
        html.push_str("</colgroup>");
        for row in 1..=bounds.end_row {
            html.push_str("<tr>");
            for column in 1..=bounds.end_column {
                if let Some(covering) = sheet.merge_covering(row, column)
                    && (covering.start_row != row || covering.start_column != column)
                {
                    continue;
                }
                let (row_span, column_span) = match sheet.merge_covering(row, column) {
                    Some(covering) => (covering.rows(), covering.columns()),
                    None => (1, 1),
                };
                let cell = sheet.cell(row, column);
                let style = cell.and_then(|cell| cell.style.as_ref());
                html.push_str("<td");
                if row_span > 1 {
                    html.push_str(&format!(" rowspan=\"{row_span}\""));
                }
                if column_span > 1 {
                    html.push_str(&format!(" colspan=\"{column_span}\""));
                }
                if let Some(style) = style {
                    let mut declarations: Vec<String> = Vec::new();
                    if style.bold.unwrap_or(false) {
                        declarations.push("font-weight:bold".to_owned());
                    }
                    if style.italic.unwrap_or(false) {
                        declarations.push("font-style:italic".to_owned());
                    }
                    if let Some(fill) = style.fill.as_deref().and_then(css_color) {
                        declarations.push(format!("background:{fill}"));
                    }
                    if !declarations.is_empty() {
                        html.push_str(&format!(" style=\"{}\"", declarations.join(";")));
                    }
                }
                html.push('>');
                if let Some(cell) = cell {
                    html.push_str(&escape_html(&eval::value_of(cell).display_text()).replace('\n', "<br>"));
                }
                html.push_str("</td>");
            }
            html.push_str("</tr>");
        }
    }
    html.push_str("</table></body></html>");
    html
}

fn escape_html(text: &str) -> String {
    text.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

fn css_color(value: &str) -> Option<String> {
    let hex = value.trim().trim_start_matches('#');
    match hex.len() {
        6 if hex.chars().all(|character| character.is_ascii_hexdigit()) => Some(format!("#{hex}")),
        8 if hex.chars().all(|character| character.is_ascii_hexdigit()) => Some(format!("#{}", &hex[2..])),
        _ => None,
    }
}

/// Compares a written package with the project it came from.
fn verify_xlsx(project: &Project, bytes: &[u8]) -> Result<(), ServiceError> {
    let workbook = document_formats::import::xlsx::import_xlsx_bytes("verification", bytes)
        .map_err(|error| ServiceError::io(IoFailureReason::read_back_failed(error.to_string())))?;
    let readback = xlsx::project_from_workbook(workbook, project.title.clone());
    if readback.sheets.len() != project.sheets.len() {
        return Err(ServiceError::io(IoFailureReason::LostSheet));
    }
    for (written, read) in project.sheets.iter().zip(&readback.sheets) {
        if written.cells.len() != read.cells.len() {
            return Err(ServiceError::io(IoFailureReason::lost_cells(
                written.name.clone(),
                written.cells.len(),
                read.cells.len(),
            )));
        }
        for (expected, actual) in written.cells.iter().zip(&read.cells) {
            // Formula cells carry their result in `computed`/`cached`, so compare
            // what a reader sees rather than the optional literal fallback. An
            // unsupported formula writes only the imported cache.
            let expected_value = if expected.computed_state == Some(model::ComputedState::Unsupported) {
                expected.cached.clone().unwrap_or(CellValue::Empty)
            }
            else {
                eval::value_of(expected)
            };
            if expected.reference != actual.reference
                || expected_value != eval::value_of(actual)
                || expected.formula != actual.formula
            {
                return Err(ServiceError::io(IoFailureReason::changed_cell(
                    written.name.clone(),
                    expected.reference.clone(),
                )));
            }
        }
    }
    if readback.names.len() != project.names.len() {
        return Err(ServiceError::io(IoFailureReason::lost_names(readback.names.len(), project.names.len())));
    }
    for named in &project.names {
        let sheet_name = project.sheets.iter().find(|sheet| sheet.id == named.sheet).map(|sheet| sheet.name.clone());
        let kept = readback.names.iter().any(|read| {
            read.name == named.name
                && read.range == named.range
                && readback.sheets.iter().find(|sheet| sheet.id == read.sheet).map(|sheet| sheet.name.clone()) == sheet_name
        });
        if !kept {
            return Err(ServiceError::io(IoFailureReason::changed_name(named.name.clone())));
        }
    }
    Ok(())
}

/// Applies edits to one open workbook.
pub fn edit(handle: u64, request: &Value) -> Result<Value, ServiceError> {
    store::with_mut(handle, |entry| -> Result<Value, ServiceError> {
        if let Some(expected) = request.get("expectedRevision").and_then(Value::as_u64)
            && expected != entry.revision
        {
            return Err(ServiceError::revision_conflict(expected, entry.revision));
        }
        let operations = request
            .get("operations")
            .and_then(Value::as_array)
            .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("edit", "operations")))?;
        let mut project = entry.project.clone();
        let mut replacements = 0usize;
        let mut affected: Vec<Value> = Vec::new();
        for operation in operations {
            replacements += apply_operation(&mut project, operation, &mut affected)?;
        }
        project.normalize();
        eval::recalculate(&mut project);
        entry.project = project;
        entry.revision += 1;
        Ok(json!({
            "revision": entry.revision,
            "workbook": summary_json(handle, entry),
            "replacements": replacements,
            "affected": affected,
        }))
    })?
}

fn apply_operation(project: &mut Project, operation: &Value, affected: &mut Vec<Value>) -> Result<usize, ServiceError> {
    let kind = operation
        .get("op")
        .and_then(Value::as_str)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("an operation", "op")))?;
    let replacements = match kind {
        "workbook.setTitle" => {
            let title = operation
                .get("title")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|title| !title.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("workbook.setTitle", "title")))?;
            project.title = title.to_owned();
            0
        }
        "cell.set" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let reference = operation.get("reference").and_then(Value::as_str).unwrap_or("");
            let (row, column) = reference::parse_reference(reference)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(reference, "an A1 cell reference")))?;
            let formula = operation
                .get("formula")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|formula| !formula.is_empty())
                .map(|formula| if formula.starts_with('=') { formula.to_owned() } else { format!("={formula}") });
            let value = match operation.get("value") {
                Some(value) if !value.is_null() => value_from_json(value)?,
                _ => CellValue::Empty,
            };
            if formula.is_none() && value.is_empty() {
                return Err(ServiceError::argument(ArgumentReason::missing("cell.set", "value or formula")));
            }
            sheet.write_cell(row, column, value, formula, None);
            0
        }
        "cell.clear" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let reference = operation.get("reference").and_then(Value::as_str).unwrap_or("");
            let (row, column) = reference::parse_reference(reference)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(reference, "an A1 cell reference")))?;
            let keep_style = operation.get("keepStyle").and_then(Value::as_bool).unwrap_or(false);
            if let Ok(index) = sheet.cells.binary_search_by_key(&(row, column), |cell| (cell.row, cell.column)) {
                if keep_style && sheet.cells[index].style.is_some() {
                    let cell = &mut sheet.cells[index];
                    cell.value = CellValue::Empty;
                    cell.formula = None;
                    cell.cached = None;
                    cell.computed = None;
                    cell.computed_state = None;
                }
                else {
                    sheet.cells.remove(index);
                }
            }
            0
        }
        "sheet.add" => {
            let name = required_name(operation)?;
            if project.sheets.iter().any(|sheet| sheet.name.eq_ignore_ascii_case(&name)) {
                return Err(ServiceError::argument(ArgumentReason::already_exists("sheet", name)));
            }
            let id = project.allocate_sheet_id();
            let index =
                operation.get("index").and_then(Value::as_u64).map(|index| index as usize).unwrap_or(project.sheets.len());
            let index = index.min(project.sheets.len());
            let mut sheet = Sheet::new(id, name, index as u32);
            sheet.index = index as u32;
            project.sheets.insert(index, sheet);
            project.reindex();
            0
        }
        "sheet.rename" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let name = required_name(operation)?;
            let index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
            if project.sheets.iter().enumerate().any(|(other, sheet)| other != index && sheet.name.eq_ignore_ascii_case(&name))
            {
                return Err(ServiceError::argument(ArgumentReason::already_exists("sheet", name)));
            }
            project.sheets[index].name = name;
            0
        }
        "sheet.remove" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
            if project.sheets.len() == 1 {
                return Err(ServiceError::argument(ArgumentReason::must_keep("sheet")));
            }
            let id = project.sheets[index].id.clone();
            project.sheets.remove(index);
            project.names.retain(|named| named.sheet != id);
            project.reindex();
            0
        }
        "sheet.setVisibility" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
            let requested = operation
                .get("visibility")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|visibility| !visibility.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("sheet.setVisibility", "visibility")))?;
            let visibility = match requested.to_ascii_lowercase().as_str() {
                "visible" => model::SheetVisibility::Visible,
                "hidden" => model::SheetVisibility::Hidden,
                "veryhidden" => model::SheetVisibility::VeryHidden,
                _ => {
                    return Err(ServiceError::argument(ArgumentReason::unknown_value("sheet.setVisibility", "visibility", requested, "`visible`, `hidden` or `veryHidden`")));
                }
            };
            if !visibility.is_visible()
                && project.sheets.iter().enumerate().all(|(other, sheet)| other == index || !sheet.visibility.is_visible())
            {
                return Err(ServiceError::argument(ArgumentReason::must_keep("visible sheet")));
            }
            project.sheets[index].visibility = visibility;
            0
        }
        "sheet.setAutoFilter" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let filter = match operation.get("range") {
                None | Some(Value::Null) => None,
                Some(Value::String(text)) => Some(reference::parse_range(text).ok_or_else(|| {
                    ServiceError::argument(ArgumentReason::missing("sheet.setAutoFilter", "range"))
                })?),
                Some(_) => return Err(ServiceError::argument(ArgumentReason::wrong_type("sheet.setAutoFilter", "range", "an A1 range string or `null`"))),
            };
            sheet.auto_filter = filter;
            0
        }
        "name.define" => {
            let name = operation
                .get("name")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|name| !name.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("name.define", "name")))?;
            if reference::parse_reference(name).is_some() || name.contains(':') {
                return Err(ServiceError::argument(ArgumentReason::reserved_name(name)));
            }
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("name.define", "range")))?;
            if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
                return Err(ServiceError::argument(ArgumentReason::leaves_grid("named range", range.reference())));
            }
            let sheet_id = project.sheets[index].id.clone();
            match project.names.iter_mut().find(|named| named.name.eq_ignore_ascii_case(name)) {
                Some(existing) => {
                    existing.name = name.to_owned();
                    existing.sheet = sheet_id;
                    existing.range = range;
                }
                None => project.names.push(NamedRange { name: name.to_owned(), sheet: sheet_id, range }),
            }
            0
        }
        "name.remove" => {
            let name = operation
                .get("name")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|name| !name.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("name.remove", "name")))?;
            let before = project.names.len();
            project.names.retain(|named| !named.name.eq_ignore_ascii_case(name));
            if project.names.len() == before {
                return Err(ServiceError::not_found(ObjectKind::DefinedName, name));
            }
            0
        }
        "name.rename" => {
            let name = operation
                .get("name")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|name| !name.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("name.rename", "name")))?;
            let renamed = operation
                .get("to")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|name| !name.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("name.rename", "to")))?;
            if reference::parse_reference(renamed).is_some() || renamed.contains(':') {
                return Err(ServiceError::argument(ArgumentReason::reserved_name(renamed)));
            }
            let index = project
                .names
                .iter()
                .position(|named| named.name.eq_ignore_ascii_case(name))
                .ok_or_else(|| ServiceError::not_found(ObjectKind::DefinedName, name))?;
            if project.names.iter().enumerate().any(|(other, named)| other != index && named.name.eq_ignore_ascii_case(renamed))
            {
                return Err(ServiceError::argument(ArgumentReason::already_exists("defined name", renamed)));
            }
            project.names[index].name = renamed.to_owned();
            0
        }
        "range.clear" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.clear", "range")))?;
            sheet.clear_range(&range);
            0
        }
        "range.clearContents" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.clearContents", "range")))?;
            for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    if let Some(cell) = sheet.cell(row, column).cloned() {
                        sheet.set_cell(model::Cell {
                            value: CellValue::Empty,
                            formula: None,
                            cached: None,
                            computed: None,
                            computed_state: None,
                            ..cell
                        });
                    }
                }
            }
            0
        }
        "range.sort" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.sort", "range")))?;
            if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
                return Err(ServiceError::argument(ArgumentReason::leaves_grid("sort range", range.reference())));
            }
            let keys = sort_keys(operation, &range)?;
            let has_header = operation.get("hasHeader").and_then(Value::as_bool).unwrap_or(false);
            // Formula keys sort by the value a reader sees, not a stale cache.
            eval::recalculate(project);
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range)) {
                return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.sort", "move rows through", merged.reference())));
            }
            let first_row = range.start_row + u32::from(has_header);
            if first_row <= range.end_row {
                let mut records = Vec::new();
                for row in first_row..=range.end_row {
                    let cells = (range.start_column..=range.end_column)
                        .map(|column| sheet.cell(row, column).cloned())
                        .collect::<Vec<_>>();
                    records.push(cells);
                }
                records.sort_by(|left, right| compare_sort_records(left, right, range.start_column, &keys));
                let body = CellRange {
                    start_row: first_row,
                    end_row: range.end_row,
                    start_column: range.start_column,
                    end_column: range.end_column,
                };
                sheet.clear_range(&body);
                for (offset, cells) in records.into_iter().enumerate() {
                    let row = first_row + offset as u32;
                    for (column_offset, cell) in cells.into_iter().enumerate() {
                        let Some(mut cell) = cell
                        else {
                            continue;
                        };
                        cell.row = row;
                        cell.column = range.start_column + column_offset as u32;
                        cell.reference = reference::format_reference(cell.row, cell.column);
                        sheet.set_cell(cell);
                    }
                }
            }
            affected.push(range_effect(project, operation, "range.sort", &range));
            0
        }
        "range.removeDuplicates" => {
            let removed = remove_duplicate_rows(project, operation)?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.removeDuplicates", "range")))?;
            affected.push(json!({
                "op": "range.removeDuplicates",
                "sheet": project.sheet(operation.get("sheet").and_then(Value::as_str).unwrap_or(""))
                    .map(|sheet| sheet.name.clone())
                    .unwrap_or_default(),
                "range": range.reference(),
                "removed": removed,
            }));
            0
        }
        "range.removeEmptyRows" => {
            let removed = remove_empty_rows(project, operation)?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.removeEmptyRows", "range")))?;
            affected.push(json!({
                "op": "range.removeEmptyRows",
                "sheet": project.sheet(operation.get("sheet").and_then(Value::as_str).unwrap_or(""))
                    .map(|sheet| sheet.name.clone())
                    .unwrap_or_default(),
                "range": range.reference(),
                "removed": removed,
            }));
            0
        }
        "range.removeEmptyColumns" => {
            let removed = remove_empty_columns(project, operation)?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.removeEmptyColumns", "range")))?;
            affected.push(json!({
                "op": "range.removeEmptyColumns",
                "sheet": project.sheet(operation.get("sheet").and_then(Value::as_str).unwrap_or(""))
                    .map(|sheet| sheet.name.clone())
                    .unwrap_or_default(),
                "range": range.reference(),
                "removed": removed,
            }));
            0
        }
        "range.fillSeries" => {
            let filled = fill_series(project, operation)?;
            affected.push(range_effect(project, operation, "range.fillSeries", &filled));
            0
        }
        "range.transpose" => {
            let written = transpose(project, operation)?;
            affected.push(range_effect(project, operation, "range.transpose", &written));
            0
        }
        "range.copy" => {
            let written = copy_range(project, operation)?;
            affected.push(range_effect(project, operation, "range.copy", &written));
            0
        }
        "range.move" => {
            let written = move_range(project, operation)?;
            affected.push(range_effect(project, operation, "range.move", &written));
            0
        }
        "range.swap" => {
            let written = swap_range(project, operation)?;
            affected.push(range_effect(project, operation, "range.swap", &written));
            0
        }
        "range.insert" => {
            let written = structure::insert_range(project, operation)?;
            affected.push(range_effect(project, operation, "range.insert", &written));
            0
        }
        "range.delete" => {
            let written = structure::delete_range(project, operation)?;
            affected.push(range_effect(project, operation, "range.delete", &written));
            0
        }
        "range.flip" => {
            let written = flip_range(project, operation)?;
            affected.push(range_effect(project, operation, "range.flip", &written));
            0
        }
        "range.fill" => {
            let written = fill_range(project, operation)?;
            affected.push(range_effect(project, operation, "range.fill", &written));
            0
        }
        "range.set" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let start = operation
                .get("start")
                .and_then(Value::as_str)
                .and_then(reference::parse_reference)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.set", "start")))?;
            let rows = operation
                .get("rows")
                .and_then(Value::as_array)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.set", "rows")))?;
            for (row_offset, row) in rows.iter().enumerate() {
                let cells = row
                    .as_array()
                    .ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type("range.set", "row", "an array of cell inputs")))?;
                for (column_offset, input) in cells.iter().enumerate() {
                    let row = start.0.checked_add(row_offset as u32).filter(|row| *row <= 1_048_576);
                    let column = start.1.checked_add(column_offset as u32).filter(|column| *column <= 16_384);
                    let (Some(row), Some(column)) = (row, column)
                    else {
                        return Err(ServiceError::argument(ArgumentReason::leaves_grid("`range.set` matrix", "")));
                    };
                    let (value, formula) = range_cell_input(input)?;
                    sheet.write_cell(row, column, value, formula, None);
                }
            }
            0
        }
        "range.append" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let origin = operation.get("start").and_then(Value::as_str).and_then(reference::parse_reference).unwrap_or((1, 1));
            let rows = operation
                .get("rows")
                .and_then(Value::as_array)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.append", "rows")))?;
            let last_row =
                sheet.cells.iter().filter(|cell| !cell.value.is_empty() || cell.formula.is_some()).map(|cell| cell.row).max();
            let start_row = last_row.map_or(origin.0, |row| row + 1).max(origin.0);
            for (row_offset, row) in rows.iter().enumerate() {
                let cells = row
                    .as_array()
                    .ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type("range.append", "row", "an array of cell inputs")))?;
                for (column_offset, input) in cells.iter().enumerate() {
                    let row = start_row.checked_add(row_offset as u32).filter(|row| *row <= 1_048_576);
                    let column = origin.1.checked_add(column_offset as u32).filter(|column| *column <= 16_384);
                    let (Some(row), Some(column)) = (row, column)
                    else {
                        return Err(ServiceError::argument(ArgumentReason::leaves_grid("`range.append` matrix", "")));
                    };
                    let (value, formula) = range_cell_input(input)?;
                    sheet.write_cell(row, column, value, formula, None);
                }
            }
            0
        }
        "format.set" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.set", "range")))?;
            let style = style_from_json(
                operation.get("style").ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.set", "style")))?,
            )?;
            for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    let mut cell = sheet.cell(row, column).cloned().unwrap_or_else(|| model::Cell {
                        reference: reference::format_reference(row, column),
                        row,
                        column,
                        value: CellValue::Empty,
                        formula: None,
                        cached: None,
                        style: None,
                        computed: None,
                        computed_state: None,
                    });
                    cell.style = Some(merge_style(cell.style.as_ref(), &style));
                    sheet.set_cell(cell);
                }
            }
            0
        }
        "format.copy" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let source = operation
                .get("source")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .filter(|range| range.start_row == range.end_row && range.start_column == range.end_column)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.copy", "source")))?;
            let target = operation
                .get("target")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.copy", "target")))?;
            let style = sheet
                .cell(source.start_row, source.start_column)
                .ok_or_else(|| {
                    ServiceError::argument(ArgumentReason::no_source_cell("format.copy", source.reference()))
                })?
                .style
                .clone()
                .unwrap_or_default();
            for row in target.start_row..=target.end_row {
                for column in target.start_column..=target.end_column {
                    let mut cell = sheet.cell(row, column).cloned().unwrap_or_else(|| model::Cell {
                        reference: reference::format_reference(row, column),
                        row,
                        column,
                        value: CellValue::Empty,
                        formula: None,
                        cached: None,
                        style: None,
                        computed: None,
                        computed_state: None,
                    });
                    cell.style = if style.is_empty() { None } else { Some(style.clone()) };
                    sheet.set_cell(cell);
                }
            }
            0
        }
        "format.clear" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.clear", "range")))?;
            for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    if let Some(cell) = sheet.cell(row, column).cloned() {
                        sheet.set_cell(model::Cell { style: None, ..cell });
                    }
                }
            }
            0
        }
        "format.number" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.number", "range")))?;
            let code = number_format_code(operation)?;
            let style = model::CellStyle { number_format: Some(code), ..model::CellStyle::default() };
            for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    let mut cell = sheet.cell(row, column).cloned().unwrap_or_else(|| model::Cell {
                        reference: reference::format_reference(row, column),
                        row,
                        column,
                        value: CellValue::Empty,
                        formula: None,
                        cached: None,
                        style: None,
                        computed: None,
                        computed_state: None,
                    });
                    cell.style = Some(merge_style(cell.style.as_ref(), &style));
                    sheet.set_cell(cell);
                }
            }
            0
        }
        "merge.set" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let start = operation
                .get("start")
                .and_then(Value::as_str)
                .and_then(reference::parse_reference)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("merge.set", "start")))?;
            let end = operation
                .get("end")
                .and_then(Value::as_str)
                .and_then(reference::parse_reference)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("merge.set", "end")))?;
            let merge = operation
                .get("merge")
                .and_then(Value::as_bool)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type("merge.set", "merge", "a boolean")))?;
            let range = CellRange::between(start.0, start.1, end.0, end.1);
            if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
                return Err(ServiceError::argument(ArgumentReason::leaves_grid("merged range", range.reference())));
            }
            if merge {
                if let Some(other) = sheet.merged.iter().find(|other| **other != range && other.overlaps(&range)) {
                    return Err(ServiceError::argument(ArgumentReason::merged_overlap(range.reference(), other.reference())));
                }
                if !sheet.merged.contains(&range) {
                    sheet.merged.push(range);
                }
            }
            else {
                sheet.merged.retain(|existing| !existing.overlaps(&range));
            }
            0
        }
        "sheet.freeze" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
            let count_of = |name: &str| -> Result<Option<u32>, ServiceError> {
                match operation.get(name) {
                    None | Some(Value::Null) => Ok(None),
                    Some(value) => value
                        .as_u64()
                        .and_then(|value| u32::try_from(value).ok())
                        .map(Some)
                        .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("sheet.freeze", name, "a non-negative integer"))),
                }
            };
            let rows = count_of("rows")?;
            let columns = count_of("columns")?;
            let boundary = operation.get("cell").and_then(Value::as_str).map(str::trim).filter(|cell| !cell.is_empty());
            let clear = operation.get("clear").and_then(Value::as_bool).unwrap_or(false);
            if clear || (boundary.is_none() && rows.is_none() && columns.is_none()) {
                project.sheets[index].freeze = None;
            }
            else {
                let (rows, columns) = match boundary {
                    Some(cell) => {
                        if rows.is_some() || columns.is_some() {
                            return Err(ServiceError::argument(ArgumentReason::exclusive_fields("sheet.freeze", "cell", "rows and columns")));
                        }
                        let (row, column) = reference::parse_reference(cell)
                            .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(cell, "an A1 cell reference")))?;
                        (row - 1, column - 1)
                    }
                    None => {
                        let rows = rows.ok_or_else(|| {
                            ServiceError::argument(ArgumentReason::missing("sheet.freeze", "rows and columns or a cell boundary"))
                        })?;
                        let columns = columns.ok_or_else(|| {
                            ServiceError::argument(ArgumentReason::missing("sheet.freeze", "rows and columns or a cell boundary"))
                        })?;
                        (rows, columns)
                    }
                };
                let sheet = &project.sheets[index];
                if rows > 1_048_576 || columns > 16_384 {
                    return Err(ServiceError::argument(ArgumentReason::leaves_grid("frozen pane", "")));
                }
                // A freeze band past the used rectangle would freeze empty space,
                // so the boundary stays inside the rows and columns the sheet uses.
                let used_rows = sheet.last_row();
                let used_columns = sheet.last_column();
                if (used_rows > 0 && rows > used_rows) || (used_columns > 0 && columns > used_columns) {
                    return Err(ServiceError::argument(ArgumentReason::out_of_range("sheet.freeze", "rows and columns", format!("inside the used range, which ends at row {used_rows} and column {used_columns}"))));
                }
                project.sheets[index].freeze =
                    if rows == 0 && columns == 0 { None } else { Some(model::Freeze { columns, rows }) };
            }
            0
        }
        "column.setWidth" => {
            let column = layout_column(operation)?;
            let width = required_number(operation, "column.setWidth", "width")?;
            if !(0.1..=255.0).contains(&width) {
                return Err(ServiceError::argument(ArgumentReason::out_of_range("column.setWidth", "width", "between 0.1 and 255")));
            }
            let hidden = layout_hidden(operation)?;
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            set_column_layout(sheet, column, width, hidden);
            0
        }
        "row.setHeight" => {
            let row = operation
                .get("row")
                .and_then(Value::as_u64)
                .filter(|row| (1..=1_048_576).contains(row))
                .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("row.setHeight", "row", "between 1 and 1048576")))?
                as u32;
            let height = required_number(operation, "row.setHeight", "height")?;
            if !(0.0..=409.0).contains(&height) {
                return Err(ServiceError::argument(ArgumentReason::out_of_range("row.setHeight", "height", "between 0 and 409")));
            }
            let hidden = layout_hidden(operation)?;
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            set_row_layout(sheet, row, height, hidden);
            0
        }
        "cell.replaceText" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet_name = project.sheet(key).map(|sheet| sheet.name.clone()).unwrap_or_else(|| key.to_owned());
            let requested = operation.get("range").and_then(Value::as_str).map(str::trim).filter(|range| !range.is_empty());
            let requested = requested
                .map(|range| {
                    reference::parse_range(range)
                        .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(range, "an A1 range such as `A1:C4`")))
                })
                .transpose()?;
            let find = operation
                .get("find")
                .and_then(Value::as_str)
                .filter(|find| !find.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("cell.replaceText", "find")))?;
            let replacement = operation.get("replace").and_then(Value::as_str).unwrap_or("");
            let match_case = operation.get("matchCase").and_then(Value::as_bool).unwrap_or(false);
            let limit = match operation.get("limit") {
                None | Some(Value::Null) => None,
                Some(value) => Some(
                    value
                        .as_u64()
                        .and_then(|limit| usize::try_from(limit).ok())
                        .filter(|limit| *limit >= 1)
                        .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("cell.replaceText", "limit", "a positive integer")))?,
                ),
            };
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let range = match requested {
                Some(range) => range,
                None => sheet.actual_range().ok_or_else(|| {
                    ServiceError::argument(ArgumentReason::missing("cell.replaceText", "range"))
                })?,
            };
            let mut budget = limit.unwrap_or(usize::MAX);
            let mut replacements = 0usize;
            'cells: for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    if budget == 0 {
                        break 'cells;
                    }
                    let Some(mut cell) = sheet.cell(row, column).cloned()
                    else {
                        continue;
                    };
                    if cell.formula.is_some() {
                        continue;
                    }
                    let CellValue::Text { text } = &cell.value
                    else {
                        continue;
                    };
                    let (next, replaced) = replace_occurrences(text, find, replacement, match_case, budget);
                    if replaced > 0 {
                        budget -= replaced;
                        replacements += replaced;
                        cell.value = CellValue::text(next);
                        sheet.set_cell(cell);
                    }
                }
            }
            affected.push(json!({
                "op": "cell.replaceText",
                "sheet": sheet_name,
                "range": range.reference(),
                "replaced": replacements,
            }));
            replacements
        }
        "range.setTextCase" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet_name = project.sheet(key).map(|sheet| sheet.name.clone()).unwrap_or_else(|| key.to_owned());
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.setTextCase", "range")))?;
            let requested = operation
                .get("case")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|mode| !mode.is_empty())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.setTextCase", "case")))?;
            let mode = match requested.to_ascii_lowercase().as_str() {
                "upper" => TextCase::Upper,
                "lower" => TextCase::Lower,
                "title" => TextCase::Title,
                other => {
                    return Err(ServiceError::argument(ArgumentReason::unknown_value(
                        "range.setTextCase",
                        "case",
                        other,
                        "`upper`, `lower` or `title`",
                    )));
                }
            };
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let mut changed = 0usize;
            for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    let Some(mut cell) = sheet.cell(row, column).cloned()
                    else {
                        continue;
                    };
                    if cell.formula.is_some() {
                        continue;
                    }
                    let CellValue::Text { text } = &cell.value
                    else {
                        continue;
                    };
                    let next = mode.apply(text);
                    if next != *text {
                        cell.value = CellValue::text(next);
                        sheet.set_cell(cell);
                        changed += 1;
                    }
                }
            }
            affected.push(json!({
                "op": "range.setTextCase",
                "sheet": sheet_name,
                "range": range.reference(),
                "changed": changed,
            }));
            0
        }
        "range.trimText" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet_name = project.sheet(key).map(|sheet| sheet.name.clone()).unwrap_or_else(|| key.to_owned());
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.trimText", "range")))?;
            let collapse = match operation.get("collapse") {
                None | Some(Value::Null) => false,
                Some(Value::Bool(flag)) => *flag,
                Some(_) => return Err(ServiceError::argument(ArgumentReason::wrong_type("range.trimText", "collapse", "a boolean"))),
            };
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let mut changed = 0usize;
            for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    let Some(mut cell) = sheet.cell(row, column).cloned()
                    else {
                        continue;
                    };
                    if cell.formula.is_some() {
                        continue;
                    }
                    let CellValue::Text { text } = &cell.value
                    else {
                        continue;
                    };
                    let next =
                        if collapse { text.split_whitespace().collect::<Vec<_>>().join(" ") } else { text.trim().to_string() };
                    if next != *text {
                        cell.value = CellValue::text(next);
                        sheet.set_cell(cell);
                        changed += 1;
                    }
                }
            }
            affected.push(json!({
                "op": "range.trimText",
                "sheet": sheet_name,
                "range": range.reference(),
                "changed": changed,
            }));
            0
        }
        "range.round" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let sheet_name = project.sheet(key).map(|sheet| sheet.name.clone()).unwrap_or_else(|| key.to_owned());
            let range = operation
                .get("range")
                .and_then(Value::as_str)
                .and_then(reference::parse_range)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.round", "range")))?;
            let places = match operation.get("places") {
                None | Some(Value::Null) => 0,
                Some(value) => value
                    .as_u64()
                    .and_then(|value| u32::try_from(value).ok())
                    .filter(|value| *value <= 15)
                    .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("range.round", "places", "a whole number between 0 and 15")))?,
            };
            let mode = match operation.get("mode") {
                None | Some(Value::Null) => "half-up",
                Some(Value::String(text)) => match text.trim().to_ascii_lowercase().as_str() {
                    "half-up" => "half-up",
                    "up" => "up",
                    "down" => "down",
                    other => {
                        return Err(ServiceError::argument(ArgumentReason::unknown_value(
                            "range.round",
                            "mode",
                            other,
                            "`half-up`, `up` or `down`",
                        )));
                    }
                },
                Some(_) => return Err(ServiceError::argument(ArgumentReason::wrong_type("range.round", "mode", "`half-up`, `up` or `down`"))),
            };
            let factor = 10f64.powi(places as i32);
            let rounded = |number: f64| match mode {
                "up" => number.signum() * (number.abs() * factor).ceil() / factor,
                "down" => number.signum() * (number.abs() * factor).floor() / factor,
                _ => (number * factor + 0.5).floor() / factor,
            };
            let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
            let mut changed = 0usize;
            for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    let Some(mut cell) = sheet.cell(row, column).cloned()
                    else {
                        continue;
                    };
                    if cell.formula.is_some() {
                        continue;
                    }
                    let CellValue::Number { number } = &cell.value
                    else {
                        continue;
                    };
                    let next = rounded(*number);
                    if next != *number {
                        cell.value = CellValue::number(next);
                        sheet.set_cell(cell);
                        changed += 1;
                    }
                }
            }
            affected.push(json!({
                "op": "range.round",
                "sheet": sheet_name,
                "range": range.reference(),
                "changed": changed,
            }));
            0
        }
        "sheet.duplicate" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
            let mut copy = project.sheets[index].clone();
            copy.id = project.allocate_sheet_id();
            let requested = operation.get("name").and_then(Value::as_str).map(str::trim).filter(|name| !name.is_empty());
            copy.name = match requested {
                Some(name) => {
                    if project.sheets.iter().any(|sheet| sheet.name.eq_ignore_ascii_case(name)) {
                        return Err(ServiceError::argument(ArgumentReason::already_exists("sheet", name)));
                    }
                    name.to_owned()
                }
                None => unique_sheet_name(project, &format!("{} Copy", copy.name)),
            };
            let insert = index + 1;
            project.sheets.insert(insert, copy);
            project.reindex();
            0
        }
        "sheet.move" => {
            let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
            let index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
            let target = operation
                .get("index")
                .and_then(Value::as_u64)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("sheet.move", "index")))?
                as usize;
            let sheet = project.sheets.remove(index);
            let target = target.min(project.sheets.len());
            project.sheets.insert(target, sheet);
            project.reindex();
            0
        }
        "row.insert" => {
            structure::insert_rows(project, operation)?;
            0
        }
        "row.delete" => {
            structure::delete_rows(project, operation)?;
            0
        }
        "column.insert" => {
            structure::insert_columns(project, operation)?;
            0
        }
        "column.delete" => {
            structure::delete_columns(project, operation)?;
            0
        }
        "row.swap" => {
            structure::swap_rows(project, operation)?;
            0
        }
        "column.swap" => {
            structure::swap_columns(project, operation)?;
            0
        }
        other => return Err(ServiceError::operation_unsupported(other)),
    };
    Ok(replacements)
}

/// Resolves the `column` of a `range.sort` request.
///
/// A number is a one-based offset inside the range; a letter is the absolute
/// sheet column. Either form must land inside the sorted range.
/// Reads the sort keys of one `range.sort` call.
///
/// `keys` is an ordered list of `{ column, ascending? }` entries compared left
/// to right. When it is omitted the single `column` and `ascending` fields
/// describe one key, so older scripts keep their meaning.
fn sort_keys(operation: &Value, range: &CellRange) -> Result<Vec<(u32, bool)>, ServiceError> {
    let entries = match operation.get("keys") {
        None | Some(Value::Null) => None,
        Some(Value::Array(entries)) => Some(entries),
        Some(_) => return Err(ServiceError::argument(ArgumentReason::wrong_type("range.sort", "keys", "an array of sort keys"))),
    };
    let Some(entries) = entries
    else {
        let column = sort_column(operation, range)?;
        let ascending = operation.get("ascending").and_then(Value::as_bool).unwrap_or(true);
        return Ok(vec![(column, ascending)]);
    };
    if operation.get("column").is_some() {
        return Err(ServiceError::argument(ArgumentReason::exclusive_fields("range.sort", "column", "keys")));
    }
    if entries.is_empty() {
        return Err(ServiceError::argument(ArgumentReason::missing("range.sort", "keys")));
    }
    entries
        .iter()
        .map(|entry| {
            let column = sort_column(entry, range)?;
            let ascending = entry.get("ascending").and_then(Value::as_bool).unwrap_or(true);
            Ok((column, ascending))
        })
        .collect()
}

/// Compares two rows by each sort key in turn.
///
/// Cells are read by their offset inside the sorted rectangle and sorted by the
/// value a reader sees, so a formula key uses its latest evaluated result.
fn compare_sort_records(
    left: &[Option<model::Cell>],
    right: &[Option<model::Cell>],
    start_column: u32,
    keys: &[(u32, bool)],
) -> std::cmp::Ordering {
    for (column, ascending) in keys {
        let offset = column.saturating_sub(start_column) as usize;
        let value_of = |cells: &[Option<model::Cell>]| {
            cells.get(offset).and_then(Option::as_ref).map(eval::value_of).unwrap_or(CellValue::Empty)
        };
        let ordering = compare_sort_values(&value_of(left), &value_of(right), *ascending);
        if ordering != std::cmp::Ordering::Equal {
            return ordering;
        }
    }
    std::cmp::Ordering::Equal
}

fn sort_column(operation: &Value, range: &CellRange) -> Result<u32, ServiceError> {
    let column = match operation.get("column") {
        Some(Value::Number(number)) => {
            let offset = number
                .as_u64()
                .filter(|offset| *offset >= 1)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("range.sort", "column", "a positive integer")))?;
            let offset = u32::try_from(offset).map_err(|_| ServiceError::argument(ArgumentReason::out_of_range("range.sort", "column", "a positive offset that fits the sheet grid")))?;
            range
                .start_column
                .checked_add(offset - 1)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("range.sort", "column", "inside the sheet grid")))?
        }
        Some(Value::String(text)) => reference::column_number(text.trim())
            .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(text, "a column letter such as `B`")))?,
        Some(_) => return Err(ServiceError::argument(ArgumentReason::wrong_type("range.sort", "column", "a numeric offset or a column letter"))),
        None => return Err(ServiceError::argument(ArgumentReason::missing("range.sort", "column"))),
    };
    if !range.contains(range.start_row, column) {
        return Err(ServiceError::argument(ArgumentReason::outside_range("sort column", reference::column_name(column), range.reference())));
    }
    Ok(column)
}

/// Describes the rectangle one range operation rewrote.
fn range_effect(project: &Project, operation: &Value, op: &str, range: &CellRange) -> Value {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let sheet = project.sheet(key).map(|sheet| sheet.name.clone()).unwrap_or_else(|| key.to_owned());
    json!({ "op": op, "sheet": sheet, "range": range.reference() })
}

/// Reads an optional finite number from an operation field.
fn optional_finite(operation: &Value, key: &str) -> Result<Option<f64>, ServiceError> {
    match operation.get(key) {
        None | Some(Value::Null) => Ok(None),
        Some(value) => value
            .as_f64()
            .filter(|value| value.is_finite())
            .map(Some)
            .ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type("range.fillSeries", key, "a finite number"))),
    }
}

/// Fills one single-row or single-column range with a linear series.
///
/// The first cell seeds the start and the first two cells seed the step unless
/// the request names `start` and `step` explicitly. Existing styles stay on
/// their cells, while formulas inside the range are replaced by the series.
/// With `kind: "date"` the series is a sequence of Excel date serials (the step
/// is a number of days) and every written cell also gains the `yyyy-mm-dd`
/// number format.
/// Removes duplicate rows from `range`, keeping the first occurrence.
///
/// Rows compare by the values a reader sees in the selected key columns, which
/// default to every column of the range; `hasHeader` keeps the first row in
/// place. Surviving rows move up with their values, formula sources, cached
/// results and styles, and the vacated rows at the bottom are cleared. Merged
/// ranges in the way are rejected, exactly like `range.sort`.
fn remove_duplicate_rows(project: &mut Project, operation: &Value) -> Result<usize, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.removeDuplicates", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("duplicate range", range.reference())));
    }
    let has_header = operation.get("hasHeader").and_then(Value::as_bool).unwrap_or(false);
    let keys = duplicate_key_columns(operation, &range)?;
    eval::recalculate(project);
    let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
    if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range)) {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.removeDuplicates", "move rows through", merged.reference())));
    }
    let first_row = range.start_row + u32::from(has_header);
    if first_row > range.end_row {
        return Ok(0);
    }
    let mut seen: Vec<Vec<CellValue>> = Vec::new();
    let mut kept: Vec<Vec<Option<model::Cell>>> = Vec::new();
    let mut removed = 0usize;
    for row in first_row..=range.end_row {
        let signature = keys
            .iter()
            .map(|column| sheet.cell(row, *column).map(eval::value_of).unwrap_or(CellValue::Empty))
            .collect::<Vec<_>>();
        if seen.contains(&signature) {
            removed += 1;
            continue;
        }
        seen.push(signature);
        kept.push((range.start_column..=range.end_column).map(|column| sheet.cell(row, column).cloned()).collect());
    }
    if removed == 0 {
        return Ok(0);
    }
    let body = CellRange {
        start_row: first_row,
        end_row: range.end_row,
        start_column: range.start_column,
        end_column: range.end_column,
    };
    sheet.clear_range(&body);
    for (offset, cells) in kept.into_iter().enumerate() {
        let row = first_row + offset as u32;
        for (column_offset, cell) in cells.into_iter().enumerate() {
            let Some(mut cell) = cell
            else {
                continue;
            };
            cell.row = row;
            cell.column = range.start_column + column_offset as u32;
            cell.reference = reference::format_reference(cell.row, cell.column);
            sheet.set_cell(cell);
        }
    }
    Ok(removed)
}

/// Removes rows that hold no cell anywhere inside `range`.
///
/// A row counts as empty only when the range has no cell record in it at all;
/// a styled blank, an empty string or a formula always survives, so cleanup
/// never drops authored formatting or calculations. Surviving rows move up with
/// their values, formulas and styles, and the vacated tail is cleared. Merged
/// ranges in the way are rejected, exactly like `range.sort`.
fn remove_empty_rows(project: &mut Project, operation: &Value) -> Result<usize, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.removeEmptyRows", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("empty-row range", range.reference())));
    }
    eval::recalculate(project);
    let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
    if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range)) {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.removeEmptyRows", "move rows through", merged.reference())));
    }
    let mut kept: Vec<Vec<Option<model::Cell>>> = Vec::new();
    let mut removed = 0usize;
    for row in range.start_row..=range.end_row {
        let cells = (range.start_column..=range.end_column).map(|column| sheet.cell(row, column).cloned()).collect::<Vec<_>>();
        if cells.iter().all(Option::is_none) {
            removed += 1;
            continue;
        }
        kept.push(cells);
    }
    if removed == 0 {
        return Ok(0);
    }
    sheet.clear_range(&range);
    for (offset, cells) in kept.into_iter().enumerate() {
        let row = range.start_row + offset as u32;
        for (column_offset, cell) in cells.into_iter().enumerate() {
            let Some(mut cell) = cell
            else {
                continue;
            };
            cell.row = row;
            cell.column = range.start_column + column_offset as u32;
            cell.reference = reference::format_reference(cell.row, cell.column);
            sheet.set_cell(cell);
        }
    }
    Ok(removed)
}

/// Removes columns that hold no cell anywhere inside `range`.
///
/// The column counterpart of [`remove_empty_rows`]: a column survives when it
/// has any cell record in the range, and surviving columns move left with their
/// values, formulas and styles while the vacated right edge is cleared. Merged
/// ranges in the way are rejected, exactly like `range.sort`.
fn remove_empty_columns(project: &mut Project, operation: &Value) -> Result<usize, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.removeEmptyColumns", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("empty-column range", range.reference())));
    }
    eval::recalculate(project);
    let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
    if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range)) {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.removeEmptyColumns", "move columns through", merged.reference())));
    }
    let mut kept: Vec<Vec<Option<model::Cell>>> = Vec::new();
    let mut removed = 0usize;
    for column in range.start_column..=range.end_column {
        let cells = (range.start_row..=range.end_row).map(|row| sheet.cell(row, column).cloned()).collect::<Vec<_>>();
        if cells.iter().all(Option::is_none) {
            removed += 1;
            continue;
        }
        kept.push(cells);
    }
    if removed == 0 {
        return Ok(0);
    }
    sheet.clear_range(&range);
    for (offset, cells) in kept.into_iter().enumerate() {
        let column = range.start_column + offset as u32;
        for (row_offset, cell) in cells.into_iter().enumerate() {
            let Some(mut cell) = cell
            else {
                continue;
            };
            cell.row = range.start_row + row_offset as u32;
            cell.column = column;
            cell.reference = reference::format_reference(cell.row, cell.column);
            sheet.set_cell(cell);
        }
    }
    Ok(removed)
}

/// Resolves the key columns of `range.removeDuplicates`.
///
/// A number is a one-based offset inside the range, matching `range.sort`, and
/// a string is an absolute column letter. Omitted keys mean every column.
fn duplicate_key_columns(operation: &Value, range: &CellRange) -> Result<Vec<u32>, ServiceError> {
    let Some(requested) = operation.get("keys").filter(|value| !value.is_null())
    else {
        return Ok((range.start_column..=range.end_column).collect());
    };
    let requested =
        requested.as_array().ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type("range.removeDuplicates", "keys", "an array of column offsets or letters")))?;
    if requested.is_empty() {
        return Err(ServiceError::argument(ArgumentReason::missing("range.removeDuplicates", "keys")));
    }
    let mut columns = Vec::with_capacity(requested.len());
    for item in requested {
        let column = match item {
            Value::Number(number) => {
                let offset = number
                    .as_u64()
                    .filter(|offset| *offset >= 1)
                    .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("range.removeDuplicates", "keys", "a positive integer")))?;
                let offset =
                    u32::try_from(offset).map_err(|_| ServiceError::argument(ArgumentReason::out_of_range("range.removeDuplicates", "keys", "a positive offset that fits the sheet grid")))?;
                range
                    .start_column
                    .checked_add(offset - 1)
                    .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("range.removeDuplicates", "keys", "inside the sheet grid")))?
            }
            Value::String(text) => reference::column_number(text.trim())
                .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(text, "a column letter such as `B`")))?,
            _ => return Err(ServiceError::argument(ArgumentReason::wrong_type("range.removeDuplicates", "keys", "column offsets or letters"))),
        };
        if column < range.start_column || column > range.end_column {
            return Err(ServiceError::argument(ArgumentReason::outside_range("key column", reference::column_name(column), range.reference())));
        }
        if !columns.contains(&column) {
            columns.push(column);
        }
    }
    Ok(columns)
}

fn fill_series(project: &mut Project, operation: &Value) -> Result<CellRange, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.fillSeries", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("series range", range.reference())));
    }
    let kind = match operation.get("kind") {
        None | Some(Value::Null) => "linear".to_owned(),
        Some(Value::String(text)) => text.trim().to_ascii_lowercase(),
        Some(_) => {
            return Err(ServiceError::argument(ArgumentReason::wrong_type("range.fillSeries", "kind", "`linear`, `date` or `growth`")));
        }
    };
    if kind != "linear" && kind != "date" && kind != "growth" {
        return Err(ServiceError::argument(ArgumentReason::unknown_value("range.fillSeries", "kind", kind, "`linear`, `date` or `growth`")));
    }
    let vertical = match (range.rows() > 1, range.columns() > 1) {
        (true, false) => true,
        (false, true) => false,
        (false, false) => {
            return Err(ServiceError::argument(ArgumentReason::range_shape("range.fillSeries", "a range that spans at least two cells")));
        }
        (true, true) => return Err(ServiceError::argument(ArgumentReason::range_shape("range.fillSeries", "a single row or a single column"))),
    };
    // Seed values come from evaluated cells, matching how sorting reads keys.
    eval::recalculate(project);
    let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
    if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range)) {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.fillSeries", "write through", merged.reference())));
    }
    let coordinates = if vertical {
        (range.start_row..=range.end_row).map(|row| (row, range.start_column)).collect::<Vec<_>>()
    }
    else {
        (range.start_column..=range.end_column).map(|column| (range.start_row, column)).collect::<Vec<_>>()
    };
    let seeds = coordinates
        .iter()
        .map(|(row, column)| sheet.cell(*row, *column).map(eval::value_of).unwrap_or(CellValue::Empty))
        .collect::<Vec<_>>();
    let (start, inferred) = match optional_finite(operation, "start")? {
        Some(start) => (start, false),
        None => match seeds.first() {
            Some(CellValue::Number { number }) => (*number, true),
            _ => {
                return Err(ServiceError::argument(ArgumentReason::missing("range.fillSeries", "first cell or start")));
            }
        },
    };
    let step = match optional_finite(operation, "step")? {
        Some(step) => step,
        None => match (inferred, seeds.get(1)) {
            (true, Some(CellValue::Number { number })) => number - start,
            _ => 1.0,
        },
    };
    let ratio = if kind == "growth" {
        let ratio = match optional_finite(operation, "ratio")? {
            Some(ratio) => ratio,
            None => match seeds.get(1) {
                Some(CellValue::Number { number }) if start != 0.0 => number / start,
                _ if start != 0.0 => 2.0,
                _ => {
                    return Err(ServiceError::argument(ArgumentReason::missing("range.fillSeries", "ratio")));
                }
            },
        };
        if !ratio.is_finite() || ratio == 0.0 {
            return Err(ServiceError::argument(ArgumentReason::out_of_range("range.fillSeries", "ratio", "a finite, non-zero number")));
        }
        ratio
    }
    else {
        if operation.get("ratio").is_some() {
            return Err(ServiceError::argument(ArgumentReason::field_not_applicable("ratio", "a `growth` series")));
        }
        1.0
    };
    let values = if kind == "growth" {
        let values = (0..coordinates.len()).map(|offset| start * ratio.powi(offset as i32)).collect::<Vec<_>>();
        if values.iter().any(|value| !value.is_finite()) {
            return Err(ServiceError::argument(ArgumentReason::out_of_range("range.fillSeries", "growth series", "inside the sheet's numeric range")));
        }
        values
    }
    else {
        (0..coordinates.len()).map(|offset| start + step * offset as f64).collect::<Vec<_>>()
    };
    for (offset, (row, column)) in coordinates.iter().enumerate() {
        let mut style = sheet.cell(*row, *column).and_then(|cell| cell.style.clone());
        if kind == "date" {
            let date_style = model::CellStyle { number_format: Some("yyyy-mm-dd".to_owned()), ..model::CellStyle::default() };
            style = Some(merge_style(style.as_ref(), &date_style));
        }
        let cell = model::Cell {
            reference: reference::format_reference(*row, *column),
            row: *row,
            column: *column,
            value: CellValue::number(values[offset]),
            formula: None,
            cached: None,
            style,
            computed: None,
            computed_state: None,
        };
        sheet.set_cell(cell);
    }
    Ok(range)
}

/// Moves a rectangle into the transposed rectangle anchored at `target`.
///
/// Cell contents, styles and formula sources move verbatim; relative references
/// inside formulas are not rewritten. Merges and overlapping destinations are
/// rejected because the moved cells would lose their shape.
fn transpose(project: &mut Project, operation: &Value) -> Result<CellRange, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.transpose", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("transpose range", range.reference())));
    }
    let (target_row, target_column) = operation
        .get("target")
        .and_then(Value::as_str)
        .and_then(reference::parse_reference)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.transpose", "target")))?;
    let end_row = target_row
        .checked_add(range.columns() - 1)
        .filter(|row| *row <= 1_048_576)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("transposed range", "")))?;
    let end_column = target_column
        .checked_add(range.rows() - 1)
        .filter(|column| *column <= 16_384)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("transposed range", "")))?;
    let destination = CellRange { start_row: target_row, end_row, start_column: target_column, end_column };
    if destination != range && destination.overlaps(&range) {
        return Err(ServiceError::argument(ArgumentReason::target_overlaps_source("range.transpose", destination.reference(), range.reference())));
    }
    let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
    if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range) || merged.overlaps(&destination)) {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.transpose", "move", merged.reference())));
    }
    let matrix = (range.start_row..=range.end_row)
        .map(|row| (range.start_column..=range.end_column).map(|column| sheet.cell(row, column).cloned()).collect::<Vec<_>>())
        .collect::<Vec<_>>();
    sheet.clear_range(&range);
    for (row_offset, row) in matrix.iter().enumerate() {
        for (column_offset, cell) in row.iter().enumerate() {
            let Some(cell) = cell.clone()
            else {
                continue;
            };
            let row = destination.start_row + column_offset as u32;
            let column = destination.start_column + row_offset as u32;
            let mut moved = cell;
            moved.row = row;
            moved.column = column;
            moved.reference = reference::format_reference(row, column);
            sheet.set_cell(moved);
        }
    }
    Ok(destination)
}

/// Copies a rectangle into the rectangle anchored at `target`, keeping the source.
///
/// Cell contents, styles and formula sources move verbatim; relative references
/// inside formulas are not rewritten. The source is snapshotted before the
/// destination is cleared, so overlapping source and target stay deterministic.
/// `targetSheet` optionally writes into another sheet, which keeps the source
/// untouched; either side is rejected when a merge would lose its shape.
fn copy_range(project: &mut Project, operation: &Value) -> Result<CellRange, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.copy", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("copy range", range.reference())));
    }
    let (target_row, target_column) = operation
        .get("target")
        .and_then(Value::as_str)
        .and_then(reference::parse_reference)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.copy", "target")))?;
    let end_row = target_row
        .checked_add(range.rows() - 1)
        .filter(|row| *row <= 1_048_576)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("copied range", "")))?;
    let end_column = target_column
        .checked_add(range.columns() - 1)
        .filter(|column| *column <= 16_384)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("copied range", "")))?;
    let destination = CellRange { start_row: target_row, end_row, start_column: target_column, end_column };
    let target_key =
        operation.get("targetSheet").and_then(Value::as_str).map(str::trim).filter(|sheet| !sheet.is_empty()).unwrap_or(key);
    let source_index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
    let target_index = project.sheet_index(target_key).ok_or_else(|| missing_sheet(target_key))?;
    let same_sheet = source_index == target_index;
    let source = &project.sheets[source_index];
    let blocked = if same_sheet {
        source.merged.iter().find(|merged| merged.overlaps(&range) || merged.overlaps(&destination))
    }
    else {
        source.merged.iter().find(|merged| merged.overlaps(&range))
    };
    if let Some(merged) = blocked {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.copy", "copy", merged.reference())));
    }
    if !same_sheet && let Some(merged) = project.sheets[target_index].merged.iter().find(|merged| merged.overlaps(&destination))
    {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.copy", "write over", merged.reference())));
    }
    let matrix = (range.start_row..=range.end_row)
        .map(|row| (range.start_column..=range.end_column).map(|column| source.cell(row, column).cloned()).collect::<Vec<_>>())
        .collect::<Vec<_>>();
    let sheet = &mut project.sheets[target_index];
    if !same_sheet || destination != range {
        sheet.clear_range(&destination);
    }
    for (row_offset, row) in matrix.iter().enumerate() {
        for (column_offset, cell) in row.iter().enumerate() {
            let Some(cell) = cell.clone()
            else {
                continue;
            };
            let row = destination.start_row + row_offset as u32;
            let column = destination.start_column + column_offset as u32;
            let mut copied = cell;
            copied.row = row;
            copied.column = column;
            copied.reference = reference::format_reference(row, column);
            sheet.set_cell(copied);
        }
    }
    Ok(destination)
}

/// Moves a rectangle into the rectangle anchored at `target`, clearing the source.
///
/// Cell contents, styles and formula sources travel verbatim; relative
/// references inside formulas are not rewritten. The source is snapshotted
/// before either rectangle is cleared, so overlapping source and target stay
/// deterministic. `targetSheet` optionally moves into another sheet, which
/// clears the source sheet; either side is rejected when a merge would lose its
/// shape.
fn move_range(project: &mut Project, operation: &Value) -> Result<CellRange, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.move", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("move range", range.reference())));
    }
    let (target_row, target_column) = operation
        .get("target")
        .and_then(Value::as_str)
        .and_then(reference::parse_reference)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.move", "target")))?;
    let end_row = target_row
        .checked_add(range.rows() - 1)
        .filter(|row| *row <= 1_048_576)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("moved range", "")))?;
    let end_column = target_column
        .checked_add(range.columns() - 1)
        .filter(|column| *column <= 16_384)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("moved range", "")))?;
    let destination = CellRange { start_row: target_row, end_row, start_column: target_column, end_column };
    let target_key =
        operation.get("targetSheet").and_then(Value::as_str).map(str::trim).filter(|sheet| !sheet.is_empty()).unwrap_or(key);
    let source_index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
    let target_index = project.sheet_index(target_key).ok_or_else(|| missing_sheet(target_key))?;
    let same_sheet = source_index == target_index;
    let source = &project.sheets[source_index];
    let blocked = if same_sheet {
        source.merged.iter().find(|merged| merged.overlaps(&range) || merged.overlaps(&destination))
    }
    else {
        source.merged.iter().find(|merged| merged.overlaps(&range))
    };
    if let Some(merged) = blocked {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.move", "move", merged.reference())));
    }
    if !same_sheet && let Some(merged) = project.sheets[target_index].merged.iter().find(|merged| merged.overlaps(&destination))
    {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.move", "write over", merged.reference())));
    }
    if same_sheet && destination == range {
        return Ok(destination);
    }
    let matrix = (range.start_row..=range.end_row)
        .map(|row| (range.start_column..=range.end_column).map(|column| source.cell(row, column).cloned()).collect::<Vec<_>>())
        .collect::<Vec<_>>();
    project.sheets[target_index].clear_range(&destination);
    project.sheets[source_index].clear_range(&range);
    let sheet = &mut project.sheets[target_index];
    for (row_offset, row) in matrix.iter().enumerate() {
        for (column_offset, cell) in row.iter().enumerate() {
            let Some(cell) = cell.clone()
            else {
                continue;
            };
            let row = destination.start_row + row_offset as u32;
            let column = destination.start_column + column_offset as u32;
            let mut moved = cell;
            moved.row = row;
            moved.column = column;
            moved.reference = reference::format_reference(row, column);
            sheet.set_cell(moved);
        }
    }
    Ok(destination)
}

/// Exchanges two equal-sized rectangles anchored at `range` and `target`.
///
/// Cell contents, styles and formula sources travel verbatim; relative
/// references inside formulas are not rewritten. Both rectangles are
/// snapshotted before either is cleared, so overlapping rectangles stay
/// deterministic. `targetSheet` swaps with another sheet and replaces the
/// source rectangle there. Merges are rejected because swapped cells would lose
/// their shape. The reported range is the bounding rectangle of both rectangles
/// on one sheet, or the target rectangle when the swap crosses sheets.
fn swap_range(project: &mut Project, operation: &Value) -> Result<CellRange, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.swap", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("swap range", range.reference())));
    }
    let (target_row, target_column) = operation
        .get("target")
        .and_then(Value::as_str)
        .and_then(reference::parse_reference)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.swap", "target")))?;
    let end_row = target_row
        .checked_add(range.rows() - 1)
        .filter(|row| *row <= 1_048_576)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("swapped range", "")))?;
    let end_column = target_column
        .checked_add(range.columns() - 1)
        .filter(|column| *column <= 16_384)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::leaves_grid("swapped range", "")))?;
    let destination = CellRange { start_row: target_row, end_row, start_column: target_column, end_column };
    let target_key =
        operation.get("targetSheet").and_then(Value::as_str).map(str::trim).filter(|sheet| !sheet.is_empty()).unwrap_or(key);
    let source_index = project.sheet_index(key).ok_or_else(|| missing_sheet(key))?;
    let target_index = project.sheet_index(target_key).ok_or_else(|| missing_sheet(target_key))?;
    let same_sheet = source_index == target_index;
    let source = &project.sheets[source_index];
    let blocked = if same_sheet {
        source.merged.iter().find(|merged| merged.overlaps(&range) || merged.overlaps(&destination))
    }
    else {
        source.merged.iter().find(|merged| merged.overlaps(&range))
    };
    if let Some(merged) = blocked {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.swap", "swap", merged.reference())));
    }
    if !same_sheet {
        let target = &project.sheets[target_index];
        if let Some(merged) = target.merged.iter().find(|merged| merged.overlaps(&destination)) {
            return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.swap", "swap", merged.reference())));
        }
    }
    if same_sheet && destination == range {
        return Ok(range);
    }
    let snapshot = |sheet: &model::Sheet, rect: &CellRange| -> Vec<Vec<Option<model::Cell>>> {
        (rect.start_row..=rect.end_row)
            .map(|row| (rect.start_column..=rect.end_column).map(|column| sheet.cell(row, column).cloned()).collect())
            .collect()
    };
    let source_cells = snapshot(source, &range);
    let target_cells = snapshot(&project.sheets[target_index], &destination);
    project.sheets[source_index].clear_range(&range);
    project.sheets[target_index].clear_range(&destination);
    let writes = [(source_index, &range, &target_cells), (target_index, &destination, &source_cells)];
    for (sheet_index, rect, cells) in writes {
        let sheet = &mut project.sheets[sheet_index];
        for (row_offset, row) in cells.iter().enumerate() {
            for (column_offset, cell) in row.iter().enumerate() {
                let Some(cell) = cell.clone()
                else {
                    continue;
                };
                let row = rect.start_row + row_offset as u32;
                let column = rect.start_column + column_offset as u32;
                let mut moved = cell;
                moved.row = row;
                moved.column = column;
                moved.reference = reference::format_reference(row, column);
                sheet.set_cell(moved);
            }
        }
    }
    if !same_sheet {
        return Ok(destination);
    }
    Ok(CellRange::between(
        range.start_row.min(destination.start_row),
        range.start_column.min(destination.start_column),
        range.end_row.max(destination.end_row),
        range.end_column.max(destination.end_column),
    ))
}

/// Mirrors a rectangle in place along `axis`.
///
/// `horizontal` swaps columns left to right while rows keep their position;
/// `vertical` swaps rows top to bottom while columns keep theirs. Cell
/// contents, styles and formula sources travel verbatim; relative references
/// inside formulas are not rewritten. The rectangle is snapshotted before it is
/// cleared, so every cell lands once. Merges are rejected because mirrored
/// cells would lose their shape. The reported range is the flipped rectangle.
fn flip_range(project: &mut Project, operation: &Value) -> Result<CellRange, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.flip", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("flip range", range.reference())));
    }
    let requested = operation
        .get("axis")
        .and_then(Value::as_str)
        .map(str::trim)
        .filter(|axis| !axis.is_empty())
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.flip", "axis")))?;
    let horizontal = match requested.to_ascii_lowercase().as_str() {
        "horizontal" => true,
        "vertical" => false,
        _ => {
            return Err(ServiceError::argument(ArgumentReason::unknown_value(
                "range.flip",
                "axis",
                requested,
                "`horizontal` or `vertical`",
            )));
        }
    };
    let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
    if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range)) {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.flip", "flip", merged.reference())));
    }
    if (horizontal && range.columns() == 1) || (!horizontal && range.rows() == 1) {
        return Ok(range);
    }
    let matrix = (range.start_row..=range.end_row)
        .map(|row| (range.start_column..=range.end_column).map(|column| sheet.cell(row, column).cloned()).collect::<Vec<_>>())
        .collect::<Vec<_>>();
    sheet.clear_range(&range);
    for (row_offset, row) in matrix.iter().enumerate() {
        for (column_offset, cell) in row.iter().enumerate() {
            let Some(cell) = cell.clone()
            else {
                continue;
            };
            let (row, column) = if horizontal {
                (range.start_row + row_offset as u32, range.end_column - column_offset as u32)
            }
            else {
                (range.end_row - row_offset as u32, range.start_column + column_offset as u32)
            };
            let mut moved = cell;
            moved.row = row;
            moved.column = column;
            moved.reference = reference::format_reference(row, column);
            sheet.set_cell(moved);
        }
    }
    Ok(range)
}

/// Fills the rest of a rectangle from one of its edges.
///
/// `down` copies the top row into every row below, `up` the bottom row into
/// every row above, `right` the left column into every column to its right and
/// `left` the right column into every column to its left. Cell contents, styles,
/// cached results and formula sources travel verbatim; relative references
/// inside formulas are not rewritten. A blank source cell clears its target,
/// while the source edge itself keeps its cells. Merged ranges inside the
/// rectangle are rejected. A single row filled up or down and a single column
/// filled left or right are no-ops that still report the rectangle.
fn fill_range(project: &mut Project, operation: &Value) -> Result<CellRange, ServiceError> {
    let key = operation.get("sheet").and_then(Value::as_str).unwrap_or("");
    let range = operation
        .get("range")
        .and_then(Value::as_str)
        .and_then(reference::parse_range)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.fill", "range")))?;
    if !range.is_valid() || range.end_row > 1_048_576 || range.end_column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("fill range", range.reference())));
    }
    let requested = operation
        .get("direction")
        .and_then(Value::as_str)
        .map(str::trim)
        .filter(|direction| !direction.is_empty())
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("range.fill", "direction")))?;
    let direction = requested.to_ascii_lowercase();
    let vertical = match direction.as_str() {
        "down" | "up" => true,
        "left" | "right" => false,
        _ => {
            return Err(ServiceError::argument(ArgumentReason::unknown_value(
                "range.fill",
                "direction",
                requested,
                "`down`, `up`, `left` or `right`",
            )));
        }
    };
    let sheet = project.sheet_mut(key).ok_or_else(|| missing_sheet(key))?;
    if let Some(merged) = sheet.merged.iter().find(|merged| merged.overlaps(&range)) {
        return Err(ServiceError::argument(ArgumentReason::merged_conflict("range.fill", "fill", merged.reference())));
    }
    let from_start = matches!(direction.as_str(), "down" | "right");
    if vertical {
        if range.rows() == 1 {
            return Ok(range);
        }
        let source_row = if from_start { range.start_row } else { range.end_row };
        let target_rows = if from_start { range.start_row + 1..=range.end_row } else { range.start_row..=range.end_row - 1 };
        for row in target_rows {
            for column in range.start_column..=range.end_column {
                fill_cell(sheet, source_row, column, row, column);
            }
        }
    }
    else {
        if range.columns() == 1 {
            return Ok(range);
        }
        let source_column = if from_start { range.start_column } else { range.end_column };
        let target_columns =
            if from_start { range.start_column + 1..=range.end_column } else { range.start_column..=range.end_column - 1 };
        for row in range.start_row..=range.end_row {
            for column in target_columns.clone() {
                fill_cell(sheet, row, source_column, row, column);
            }
        }
    }
    Ok(range)
}

/// Copies one source cell onto a fill target, leaving a blank source to clear the target.
fn fill_cell(sheet: &mut Sheet, source_row: u32, source_column: u32, row: u32, column: u32) {
    let copied = sheet.cell(source_row, source_column).cloned().map(|mut cell| {
        cell.row = row;
        cell.column = column;
        cell.reference = reference::format_reference(row, column);
        cell
    });
    match copied {
        Some(cell) => sheet.set_cell(cell),
        None => sheet.clear_range(&CellRange::between(row, column, row, column)),
    }
}

/// Reads a finite numeric field of an operation.
fn required_number(operation: &Value, operation_name: &str, key: &str) -> Result<f64, ServiceError> {
    operation
        .get(key)
        .and_then(Value::as_f64)
        .filter(|value| value.is_finite())
        .ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type(operation_name, key, "a finite number")))
}

/// Reads the optional `hidden` flag of a layout operation.
fn layout_hidden(operation: &Value) -> Result<Option<bool>, ServiceError> {
    match operation.get("hidden") {
        None | Some(Value::Null) => Ok(None),
        Some(Value::Bool(value)) => Ok(Some(*value)),
        Some(_) => Err(ServiceError::argument(ArgumentReason::wrong_type("layout", "hidden", "a boolean"))),
    }
}

/// Resolves the one-based column of a `column.setWidth` request.
///
/// Accepts a one-based number or a column letter such as `B`.
fn layout_column(operation: &Value) -> Result<u32, ServiceError> {
    let column = match operation.get("column") {
        Some(Value::Number(number)) => number
            .as_u64()
            .and_then(|value| u32::try_from(value).ok())
            .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("column.setWidth", "column", "a positive integer")))?,
        Some(Value::String(text)) => reference::column_number(text.trim())
            .ok_or_else(|| ServiceError::argument(ArgumentReason::not_a_reference(text, "a column letter such as `B`")))?,
        Some(_) => return Err(ServiceError::argument(ArgumentReason::wrong_type("column.setWidth", "column", "a numeric offset or a column letter"))),
        None => return Err(ServiceError::argument(ArgumentReason::missing("column.setWidth", "column"))),
    };
    if column == 0 || column > 16_384 {
        return Err(ServiceError::argument(ArgumentReason::leaves_grid("column", "")));
    }
    Ok(column)
}

/// Writes the width of one column, splitting the record that covers it and
/// merging adjacent records that share the same width, custom and hidden flag.
fn set_column_layout(sheet: &mut Sheet, column: u32, width: f64, hidden: Option<bool>) {
    let hidden = hidden.unwrap_or_else(|| {
        sheet
            .columns
            .iter()
            .rev()
            .find(|record| record.min <= column && column <= record.max)
            .map(|record| record.hidden)
            .unwrap_or(false)
    });
    let mut records: Vec<SheetColumn> = Vec::with_capacity(sheet.columns.len() + 2);
    for record in std::mem::take(&mut sheet.columns) {
        if record.max < column || record.min > column {
            records.push(record);
            continue;
        }
        if record.min < column {
            records.push(SheetColumn { max: column - 1, ..record.clone() });
        }
        if record.max > column {
            records.push(SheetColumn { min: column + 1, ..record });
        }
    }
    records.push(SheetColumn { min: column, max: column, width, custom: true, hidden });
    records.sort_by_key(|record| record.min);
    let mut merged: Vec<SheetColumn> = Vec::with_capacity(records.len());
    for record in records {
        match merged.last_mut() {
            Some(last)
                if last.max + 1 == record.min
                    && last.width == record.width
                    && last.custom == record.custom
                    && last.hidden == record.hidden =>
            {
                last.max = record.max;
            }
            _ => merged.push(record),
        }
    }
    sheet.columns = merged;
}

/// Writes the height of one row, keeping the row records sorted by index.
fn set_row_layout(sheet: &mut Sheet, row: u32, height: f64, hidden: Option<bool>) {
    if let Some(record) = sheet.rows.iter_mut().find(|record| record.index == row) {
        record.height = Some(height);
        record.custom_height = true;
        if let Some(hidden) = hidden {
            record.hidden = hidden;
        }
        return;
    }
    sheet.rows.push(SheetRow { index: row, height: Some(height), custom_height: true, hidden: hidden.unwrap_or(false) });
    sheet.rows.sort_by_key(|record| record.index);
}

/// Orders two sort keys; blanks always trail, everything else follows the
/// number < text < boolean < error ranking and flips with `ascending`.
fn compare_sort_values(left: &CellValue, right: &CellValue, ascending: bool) -> std::cmp::Ordering {
    use std::cmp::Ordering;
    match (left.is_empty(), right.is_empty()) {
        (true, true) => return Ordering::Equal,
        (true, false) => return Ordering::Greater,
        (false, true) => return Ordering::Less,
        _ => {}
    }
    let ordering = match (left, right) {
        (CellValue::Number { number: left }, CellValue::Number { number: right }) => {
            left.partial_cmp(right).unwrap_or(Ordering::Equal)
        }
        (CellValue::Number { .. }, _) => Ordering::Less,
        (_, CellValue::Number { .. }) => Ordering::Greater,
        (CellValue::Text { text: left }, CellValue::Text { text: right }) => {
            left.to_lowercase().cmp(&right.to_lowercase()).then_with(|| left.cmp(right))
        }
        (CellValue::Text { .. }, _) => Ordering::Less,
        (_, CellValue::Text { .. }) => Ordering::Greater,
        (CellValue::Bool { value: left }, CellValue::Bool { value: right }) => left.cmp(right),
        (CellValue::Bool { .. }, _) => Ordering::Less,
        (_, CellValue::Bool { .. }) => Ordering::Greater,
        (CellValue::Error { code: left }, CellValue::Error { code: right }) => left.cmp(right),
        (CellValue::Error { .. }, _) => Ordering::Less,
        (_, CellValue::Error { .. }) => Ordering::Greater,
        (CellValue::Empty, CellValue::Empty) => Ordering::Equal,
    };
    if ascending { ordering } else { ordering.reverse() }
}

/// Text case applied to a cell by `range.setTextCase`.
#[derive(Clone, Copy)]
enum TextCase {
    Upper,
    Lower,
    Title,
}

impl TextCase {
    fn apply(self, text: &str) -> String {
        match self {
            Self::Upper => text.to_uppercase(),
            Self::Lower => text.to_lowercase(),
            Self::Title => title_case(text),
        }
    }
}

/// Upper-cases the first letter of every whitespace-separated word and
/// lower-cases the rest, leaving punctuation and digits in place.
fn title_case(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut start = true;
    for character in text.chars() {
        if character.is_whitespace() {
            start = true;
            output.push(character);
        }
        else if start && character.is_alphabetic() {
            output.extend(character.to_uppercase());
            start = false;
        }
        else {
            output.extend(character.to_lowercase());
            if character.is_alphanumeric() {
                start = false;
            }
        }
    }
    output
}

/// Replaces up to `limit` non-overlapping occurrences and reports how many it replaced.
fn replace_occurrences(text: &str, find: &str, replacement: &str, match_case: bool, limit: usize) -> (String, usize) {
    let haystack: Vec<char> = text.chars().collect();
    let needle: Vec<char> = find.chars().collect();
    if needle.is_empty() || limit == 0 {
        return (text.to_owned(), 0);
    }
    let mut output = String::new();
    let mut replacements = 0usize;
    let mut index = 0usize;
    while index < haystack.len() {
        if replacements < limit
            && index + needle.len() <= haystack.len()
            && haystack[index..index + needle.len()]
                .iter()
                .zip(&needle)
                .all(|(left, right)| char_matches(*left, *right, match_case))
        {
            output.push_str(replacement);
            replacements += 1;
            index += needle.len();
        }
        else {
            output.push(haystack[index]);
            index += 1;
        }
    }
    (output, replacements)
}

fn char_matches(left: char, right: char, match_case: bool) -> bool {
    left == right || (!match_case && left.eq_ignore_ascii_case(&right))
}

/// Reads one `range.set` entry: a primitive literal or `{ formula, value? }`.
fn range_cell_input(value: &Value) -> Result<(CellValue, Option<String>), ServiceError> {
    match value {
        Value::Null => Ok((CellValue::Empty, None)),
        Value::String(text) => Ok((CellValue::text(text), None)),
        Value::Number(number) => Ok((CellValue::number(number.as_f64().unwrap_or(0.0)), None)),
        Value::Bool(value) => Ok((CellValue::boolean(*value), None)),
        Value::Object(map) => {
            let formula = map
                .get("formula")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|formula| !formula.is_empty())
                .map(|formula| if formula.starts_with('=') { formula.to_owned() } else { format!("={formula}") });
            let value = match map.get("value") {
                Some(Value::Null) | None => CellValue::Empty,
                Some(raw) => value_from_json(raw)?,
            };
            if formula.is_none() && value.is_empty() {
                return Err(ServiceError::argument(ArgumentReason::missing("range.set cell", "formula or value")));
            }
            Ok((value, formula))
        }
        _ => Err(ServiceError::argument(ArgumentReason::wrong_type("range.set cell", "cell", "null, a number, a boolean, a string or an object with `formula` and `value`"))),
    }
}

fn style_from_json(value: &Value) -> Result<model::CellStyle, ServiceError> {
    let object = value.as_object().ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.set", "style")))?;
    let style = model::CellStyle {
        bold: optional_bool(object, "bold")?,
        italic: optional_bool(object, "italic")?,
        underline: optional_bool(object, "underline")?,
        strike: optional_bool(object, "strike")?,
        font_name: optional_string(object, "fontName")?,
        font_size: optional_f32(object, "fontSize")?,
        font_color: optional_string(object, "fontColor")?,
        fill: optional_string(object, "fill")?,
        number_format: optional_string(object, "numberFormat")?,
        number_format_id: match object.get("numberFormatId") {
            None | Some(Value::Null) => None,
            Some(value) => Some(
                value
                    .as_u64()
                    .and_then(|id| u32::try_from(id).ok())
                    .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("format.set", "numberFormatId", "a non-negative integer")))?,
            ),
        },
        align: optional_string(object, "align")?,
        vertical: optional_string(object, "vertical")?,
        wrap: optional_bool(object, "wrap")?,
        borders: borders_from_json(object.get("borders"))?,
    };
    if style.is_empty() {
        return Err(ServiceError::argument(ArgumentReason::missing("format.set", "at least one style property")));
    }
    Ok(style)
}

/// Parses the `borders` object of a `format.set` style payload.
fn borders_from_json(value: Option<&Value>) -> Result<Option<model::CellStyleBorders>, ServiceError> {
    let Some(value) = value.filter(|value| !value.is_null())
    else {
        return Ok(None);
    };
    let object = value.as_object().ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type("format.set", "borders", "an object of edges")))?;
    let edge = |key: &str| -> Result<Option<model::BorderSpec>, ServiceError> {
        match object.get(key).filter(|edge| !edge.is_null()) {
            None => Ok(None),
            Some(edge) => {
                let edge = edge.as_object().ok_or_else(|| ServiceError::argument(ArgumentReason::wrong_type("format.set", "border edge", "an object")))?;
                let style = optional_string(edge, "style")?
                    .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("format.set", "border edge style")))?;
                Ok(Some(model::BorderSpec { style, color: optional_string(edge, "color")? }))
            }
        }
    };
    let borders =
        model::CellStyleBorders { top: edge("top")?, right: edge("right")?, bottom: edge("bottom")?, left: edge("left")? };
    if borders.is_empty() {
        return Err(ServiceError::argument(ArgumentReason::missing("format.set", "at least one border edge")));
    }
    Ok(Some(borders))
}

/// Resolves the number format code a `format.number` request asks for.
///
/// `kind` selects the family: `currency` builds `<symbol>#,##0.<places>`,
/// `percent` builds `0.<places>%`, `date` is the `yyyy-mm-dd` code and `plain`
/// is `General` or a fixed-decimal `0.<places>` code. `decimals` caps at 12.
fn number_format_code(operation: &Value) -> Result<String, ServiceError> {
    let kind =
        operation.get("kind").and_then(Value::as_str).map(str::trim).filter(|kind| !kind.is_empty()).ok_or_else(|| {
            ServiceError::argument(ArgumentReason::missing("format.number", "kind"))
        })?;
    let decimals = match operation.get("decimals") {
        None | Some(Value::Null) => None,
        Some(value) => Some(
            value
                .as_u64()
                .and_then(|decimals| u32::try_from(decimals).ok())
                .filter(|decimals| *decimals <= 12)
                .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("format.number", "decimals", "an integer between 0 and 12")))?,
        ),
    };
    let fraction = |places: u32| if places > 0 { format!(".{}", "0".repeat(places as usize)) } else { String::new() };
    match kind.to_ascii_lowercase().as_str() {
        "currency" => {
            let symbol = match operation.get("symbol") {
                None | Some(Value::Null) => "$".to_owned(),
                Some(Value::String(symbol)) => {
                    let symbol = symbol.trim();
                    if symbol.is_empty() || symbol.chars().count() > 3 {
                        return Err(ServiceError::argument(ArgumentReason::out_of_range("format.number", "symbol", "a non-empty string of at most three characters")));
                    }
                    symbol.to_owned()
                }
                Some(_) => return Err(ServiceError::argument(ArgumentReason::wrong_type("format.number", "symbol", "a string"))),
            };
            Ok(format!("{symbol}#,##0{}", fraction(decimals.unwrap_or(2))))
        }
        "percent" => Ok(format!("0{}%", fraction(decimals.unwrap_or(2)))),
        "date" => Ok("yyyy-mm-dd".to_owned()),
        "plain" => Ok(match decimals {
            Some(places) if places > 0 => format!("0.{}", "0".repeat(places as usize)),
            _ => "General".to_owned(),
        }),
        _ => Err(ServiceError::argument(ArgumentReason::unknown_value("format.number", "kind", kind, "`currency`, `percent`, `date` or `plain`"))),
    }
}

fn optional_bool(object: &Map<String, Value>, key: &str) -> Result<Option<bool>, ServiceError> {
    match object.get(key) {
        None | Some(Value::Null) => Ok(None),
        Some(Value::Bool(value)) => Ok(Some(*value)),
        Some(_) => Err(ServiceError::argument(ArgumentReason::wrong_type("format.set", key, "a boolean"))),
    }
}

fn optional_f32(object: &Map<String, Value>, key: &str) -> Result<Option<f32>, ServiceError> {
    match object.get(key) {
        None | Some(Value::Null) => Ok(None),
        Some(Value::Number(number)) => number
            .as_f64()
            .filter(|value| *value > 0.0)
            .map(|value| Some(value as f32))
            .ok_or_else(|| ServiceError::argument(ArgumentReason::out_of_range("format.set", key, "a positive number"))),
        Some(_) => Err(ServiceError::argument(ArgumentReason::out_of_range("format.set", key, "a positive number"))),
    }
}

fn optional_string(object: &Map<String, Value>, key: &str) -> Result<Option<String>, ServiceError> {
    match object.get(key) {
        None | Some(Value::Null) => Ok(None),
        Some(Value::String(value)) if !value.trim().is_empty() => Ok(Some(value.clone())),
        Some(_) => Err(ServiceError::argument(ArgumentReason::wrong_type("format.set", key, "a non-empty string"))),
    }
}

/// Merges one incoming style over the style already on a cell.
fn merge_style(existing: Option<&model::CellStyle>, incoming: &model::CellStyle) -> model::CellStyle {
    let base = existing.cloned().unwrap_or_default();
    model::CellStyle {
        bold: incoming.bold.or(base.bold),
        italic: incoming.italic.or(base.italic),
        underline: incoming.underline.or(base.underline),
        strike: incoming.strike.or(base.strike),
        font_name: incoming.font_name.clone().or(base.font_name),
        font_size: incoming.font_size.or(base.font_size),
        font_color: incoming.font_color.clone().or(base.font_color),
        fill: incoming.fill.clone().or(base.fill),
        number_format: incoming.number_format.clone().or(base.number_format),
        number_format_id: incoming.number_format_id.or(base.number_format_id),
        align: incoming.align.clone().or(base.align),
        vertical: incoming.vertical.clone().or(base.vertical),
        wrap: incoming.wrap.or(base.wrap),
        borders: incoming.borders.clone().or(base.borders),
    }
}

/// Allocates a sheet name that no other sheet uses.
fn unique_sheet_name(project: &Project, base: &str) -> String {
    if project.sheets.iter().all(|sheet| !sheet.name.eq_ignore_ascii_case(base)) {
        return base.to_owned();
    }
    let mut suffix = 2;
    loop {
        let candidate = format!("{base} {suffix}");
        if project.sheets.iter().all(|sheet| !sheet.name.eq_ignore_ascii_case(&candidate)) {
            return candidate;
        }
        suffix += 1;
    }
}

pub(crate) fn missing_sheet(key: &str) -> ServiceError {
    if key.is_empty() {
        ServiceError::argument(ArgumentReason::missing("an operation", "sheet"))
    }
    else {
        ServiceError::not_found(ObjectKind::Sheet, key)
    }
}

fn required_name(operation: &Value) -> Result<String, ServiceError> {
    operation
        .get("name")
        .and_then(Value::as_str)
        .map(str::trim)
        .filter(|name| !name.is_empty())
        .map(str::to_owned)
        .ok_or_else(|| ServiceError::argument(ArgumentReason::missing("an operation", "sheet name")))
}

fn value_from_json(value: &Value) -> Result<CellValue, ServiceError> {
    if let Value::Object(map) = value
        && map.contains_key("kind")
    {
        return serde_json::from_value(value.clone())
            .map_err(|error| ServiceError::argument(ArgumentReason::invalid_payload("cell value", error.to_string())));
    }
    Ok(match value {
        Value::String(text) => CellValue::text(text),
        Value::Number(number) => CellValue::number(number.as_f64().unwrap_or(0.0)),
        Value::Bool(value) => CellValue::boolean(*value),
        Value::Null => CellValue::Empty,
        _ => return Err(ServiceError::argument(ArgumentReason::wrong_type("cell.set", "value", "a string, number, boolean, null or a tagged value"))),
    })
}

/// Renders one sheet of an open workbook as SVG.
pub fn render(handle: u64, request: &Value) -> Result<Value, ServiceError> {
    let format = request.get("format").and_then(Value::as_str).unwrap_or("svg").to_ascii_lowercase();
    if format != "svg" {
        return Err(ServiceError::unsupported(&format));
    }
    store::with(handle, |entry| {
        let key = request.get("sheet").and_then(Value::as_str).unwrap_or("");
        let sheet = if key.is_empty() { entry.project.primary_sheet() } else { entry.project.sheet(key) }
            .ok_or_else(|| missing_sheet(key))?;
        Ok(json!({
            "revision": entry.revision,
            "format": "svg",
            "sheet": sheet.name,
            "sheetId": sheet.id,
            "svg": render::sheet_svg(sheet),
        }))
    })?
}

/// Releases one open workbook handle. Closing an unknown handle succeeds.
pub fn close(handle: u64) -> Result<(), ServiceError> {
    store::remove(handle);
    Ok(())
}

fn write_file(path: &Path, bytes: &[u8], overwrite: bool) -> Result<(), ServiceError> {
    if path.exists() && !overwrite {
        return Err(ServiceError::io_exists(path));
    }
    let options = PublishOptions {
        overwrite: if overwrite { OverwritePolicy::Replace } else { OverwritePolicy::RefuseExisting },
        ..PublishOptions::default()
    };
    publish_bytes_with_options(publish_target(path), bytes, options)
        .map_err(|error| ServiceError::io_write(path, IoWriteReason::publish_failed(error.to_string())))
}

/// Keeps a bare file name anchored to the working directory so the publisher
/// always has a folder to stage in.
fn publish_target(path: &Path) -> PathBuf {
    match path.parent() {
        Some(parent) if !parent.as_os_str().is_empty() => path.to_path_buf(),
        _ => PathBuf::from(".").join(path),
    }
}
