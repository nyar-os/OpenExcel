//! One stable failure of a workbook operation.

use std::{fmt, io, path::Path};

use document_spreadsheet_formula::error::params::{ErrorParams, ObjectKind};
use serde_json::Value;

/// Why a request parameter was rejected.
///
/// The variant decides both the stable `reason` key written into
/// [`ErrorParams::ArgumentInvalid`] and the human message. Callers therefore
/// pass business data (operation, field, value) instead of a ready-made
/// sentence, and a new failure kind cannot slip in as free prose.
#[derive(Debug)]
pub enum ArgumentReason {
    /// A required field is absent or blank.
    MissingField {
        /// Operation that read the field.
        operation: String,
        /// Field that was absent or blank.
        field: String,
    },
    /// A field is present but has the wrong JSON type or shape.
    WrongType {
        /// Operation that read the field.
        operation: String,
        /// Field that carried the wrong type.
        field: String,
        /// Type or shape the field should have.
        expected: String,
    },
    /// A numeric field falls outside its accepted range.
    OutOfRange {
        /// Operation that read the field.
        operation: String,
        /// Field or value that fell outside the range.
        field: String,
        /// Accepted range.
        expected: String,
    },
    /// An enumerated field holds a value outside its vocabulary.
    UnknownValue {
        /// Operation that read the field.
        operation: String,
        /// Enumerated field.
        field: String,
        /// Value the request carried.
        value: String,
        /// Values the field accepts.
        expected: String,
    },
    /// A string did not parse as the expected reference form.
    NotAReference {
        /// Text the request carried.
        value: String,
        /// Reference form the text should have.
        expected: String,
    },
    /// A rectangle would leave the sheet grid.
    LeavesGrid {
        /// Rectangle or detail that overflowed.
        what: String,
        /// Reference of the rectangle, empty when it has none.
        reference: String,
    },
    /// One request would return more than the response allows.
    TooLarge {
        /// Request or result that is too large.
        what: String,
    },
    /// A name is already taken.
    AlreadyExists {
        /// Kind of object that owns the name.
        kind: String,
        /// Name that is already taken.
        name: String,
    },
    /// A workbook must keep at least one sheet of this kind.
    MustKeep {
        /// Sheet kind that must survive.
        what: String,
    },
    /// A merged range blocks the operation.
    MergedRangeConflict {
        /// Operation that was blocked.
        operation: String,
        /// Action the operation attempted.
        action: String,
        /// Reference of the blocking merged range.
        reference: String,
    },
    /// Two merged rectangles overlap.
    MergedRangeOverlap {
        /// Reference of the requested rectangle.
        range: String,
        /// Reference of the already merged rectangle.
        other: String,
    },
    /// Two mutually exclusive fields were both supplied.
    ExclusiveFields {
        /// Operation that read the fields.
        operation: String,
        /// First alternative field.
        first: String,
        /// Second alternative field.
        second: String,
    },
    /// The rectangle does not have the shape the operation requires.
    RangeShape {
        /// Operation that read the rectangle.
        operation: String,
        /// Shape the operation requires.
        expected: String,
    },
    /// A field only applies to another operation.
    FieldNotApplicable {
        /// Field that does not apply.
        field: String,
        /// Operation the field belongs to.
        operation: String,
    },
    /// A defined name collides with a cell reference.
    ReservedName {
        /// Name that looks like a cell reference.
        name: String,
    },
    /// A row or column lies outside the addressed rectangle.
    OutsideRange {
        /// Kind of row or column that is outside.
        what: String,
        /// Row or column name.
        value: String,
        /// Reference of the addressed rectangle.
        range: String,
    },
    /// A destination would overwrite its own source.
    TargetOverlapsSource {
        /// Operation that was blocked.
        operation: String,
        /// Reference of the destination rectangle.
        target: String,
        /// Reference of the source rectangle.
        source: String,
    },
    /// A nested payload failed to decode.
    InvalidPayload {
        /// Payload that failed to decode.
        what: String,
        /// Decoder message.
        detail: String,
    },
    /// The addressed source cell holds no cell to read from.
    NoSourceCell {
        /// Operation that read the cell.
        operation: String,
        /// Reference of the empty source cell.
        reference: String,
    },
}

impl ArgumentReason {
    /// A required field is absent or blank.
    pub fn missing(operation: impl Into<String>, field: impl Into<String>) -> Self {
        Self::MissingField { operation: operation.into(), field: field.into() }
    }

    /// A field is present but has the wrong JSON type or shape.
    pub fn wrong_type(operation: impl Into<String>, field: impl Into<String>, expected: impl Into<String>) -> Self {
        Self::WrongType { operation: operation.into(), field: field.into(), expected: expected.into() }
    }

    /// A numeric field falls outside its accepted range.
    pub fn out_of_range(operation: impl Into<String>, field: impl Into<String>, expected: impl Into<String>) -> Self {
        Self::OutOfRange { operation: operation.into(), field: field.into(), expected: expected.into() }
    }

    /// An enumerated field holds a value outside its vocabulary.
    pub fn unknown_value(
        operation: impl Into<String>,
        field: impl Into<String>,
        value: impl Into<String>,
        expected: impl Into<String>,
    ) -> Self {
        Self::UnknownValue { operation: operation.into(), field: field.into(), value: value.into(), expected: expected.into() }
    }

    /// A string did not parse as the expected reference form.
    pub fn not_a_reference(value: impl Into<String>, expected: impl Into<String>) -> Self {
        Self::NotAReference { value: value.into(), expected: expected.into() }
    }

    /// A rectangle would leave the sheet grid; an empty `reference` names none.
    pub fn leaves_grid(what: impl Into<String>, reference: impl Into<String>) -> Self {
        Self::LeavesGrid { what: what.into(), reference: reference.into() }
    }

    /// One request would return more than the response allows.
    pub fn too_large(what: impl Into<String>) -> Self {
        Self::TooLarge { what: what.into() }
    }

    /// A name is already taken.
    pub fn already_exists(kind: impl Into<String>, name: impl Into<String>) -> Self {
        Self::AlreadyExists { kind: kind.into(), name: name.into() }
    }

    /// A workbook must keep at least one sheet of this kind.
    pub fn must_keep(what: impl Into<String>) -> Self {
        Self::MustKeep { what: what.into() }
    }

    /// A merged range blocks the operation.
    pub fn merged_conflict(operation: impl Into<String>, action: impl Into<String>, reference: impl Into<String>) -> Self {
        Self::MergedRangeConflict { operation: operation.into(), action: action.into(), reference: reference.into() }
    }

    /// Two merged rectangles overlap.
    pub fn merged_overlap(range: impl Into<String>, other: impl Into<String>) -> Self {
        Self::MergedRangeOverlap { range: range.into(), other: other.into() }
    }

    /// Two mutually exclusive fields were both supplied.
    pub fn exclusive_fields(operation: impl Into<String>, first: impl Into<String>, second: impl Into<String>) -> Self {
        Self::ExclusiveFields { operation: operation.into(), first: first.into(), second: second.into() }
    }

    /// The rectangle does not have the shape the operation requires.
    pub fn range_shape(operation: impl Into<String>, expected: impl Into<String>) -> Self {
        Self::RangeShape { operation: operation.into(), expected: expected.into() }
    }

    /// A field only applies to another operation.
    pub fn field_not_applicable(field: impl Into<String>, operation: impl Into<String>) -> Self {
        Self::FieldNotApplicable { field: field.into(), operation: operation.into() }
    }

    /// A defined name collides with a cell reference.
    pub fn reserved_name(name: impl Into<String>) -> Self {
        Self::ReservedName { name: name.into() }
    }

    /// A row or column lies outside the addressed rectangle.
    pub fn outside_range(what: impl Into<String>, value: impl Into<String>, range: impl Into<String>) -> Self {
        Self::OutsideRange { what: what.into(), value: value.into(), range: range.into() }
    }

    /// A destination would overwrite its own source.
    pub fn target_overlaps_source(operation: impl Into<String>, target: impl Into<String>, source: impl Into<String>) -> Self {
        Self::TargetOverlapsSource { operation: operation.into(), target: target.into(), source: source.into() }
    }

    /// A nested payload failed to decode.
    pub fn invalid_payload(what: impl Into<String>, detail: impl Into<String>) -> Self {
        Self::InvalidPayload { what: what.into(), detail: detail.into() }
    }

    /// The addressed source cell holds no cell to read from.
    pub fn no_source_cell(operation: impl Into<String>, reference: impl Into<String>) -> Self {
        Self::NoSourceCell { operation: operation.into(), reference: reference.into() }
    }

    /// Stable key written into the published `reason` parameter.
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::MissingField { .. } => "missing-field",
            Self::WrongType { .. } => "wrong-type",
            Self::OutOfRange { .. } => "out-of-range",
            Self::UnknownValue { .. } => "unknown-value",
            Self::NotAReference { .. } => "not-a-reference",
            Self::LeavesGrid { .. } => "leaves-grid",
            Self::TooLarge { .. } => "too-large",
            Self::AlreadyExists { .. } => "already-exists",
            Self::MustKeep { .. } => "must-keep",
            Self::MergedRangeConflict { .. } => "merged-range-conflict",
            Self::MergedRangeOverlap { .. } => "merged-range-overlap",
            Self::ExclusiveFields { .. } => "exclusive-fields",
            Self::RangeShape { .. } => "range-shape",
            Self::FieldNotApplicable { .. } => "field-not-applicable",
            Self::ReservedName { .. } => "reserved-name",
            Self::OutsideRange { .. } => "outside-range",
            Self::TargetOverlapsSource { .. } => "target-overlaps-source",
            Self::InvalidPayload { .. } => "invalid-payload",
            Self::NoSourceCell { .. } => "no-source-cell",
        }
    }
}

impl fmt::Display for ArgumentReason {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::MissingField { operation, field } => write!(formatter, "`{operation}` needs `{field}`"),
            Self::WrongType { operation, field, expected } => {
                write!(formatter, "`{operation}` needs `{field}` to be {expected}")
            }
            Self::OutOfRange { operation, field, expected } => {
                write!(formatter, "`{operation}` `{field}` must be {expected}")
            }
            Self::UnknownValue { operation, field, value, expected } => {
                write!(formatter, "`{value}` is not a {field} for `{operation}`; expected {expected}")
            }
            Self::NotAReference { value, expected } => write!(formatter, "`{value}` is not {expected}"),
            Self::LeavesGrid { what, reference } if reference.is_empty() => {
                write!(formatter, "`{what}` leaves the sheet grid")
            }
            Self::LeavesGrid { what, reference } => write!(formatter, "`{what}` `{reference}` leaves the sheet grid"),
            Self::TooLarge { what } => write!(formatter, "`{what}` is too large for one response"),
            Self::AlreadyExists { kind, name } => write!(formatter, "the {kind} `{name}` already exists"),
            Self::MustKeep { what } => write!(formatter, "a workbook must keep at least one {what}"),
            Self::MergedRangeConflict { operation, action, reference } => {
                write!(formatter, "`{operation}` cannot {action} merged range `{reference}`")
            }
            Self::MergedRangeOverlap { range, other } => {
                write!(formatter, "merged range `{range}` overlaps `{other}`")
            }
            Self::ExclusiveFields { operation, first, second } => {
                write!(formatter, "`{operation}` takes either `{first}` or `{second}`, not both")
            }
            Self::RangeShape { operation, expected } => write!(formatter, "`{operation}` needs {expected}"),
            Self::FieldNotApplicable { field, operation } => {
                write!(formatter, "`{field}` only applies to {operation}")
            }
            Self::ReservedName { name } => {
                write!(formatter, "`{name}` looks like a cell reference; a defined name must not")
            }
            Self::OutsideRange { what, value, range } => {
                write!(formatter, "the {what} `{value}` is outside the range `{range}`")
            }
            Self::TargetOverlapsSource { operation, target, source } => {
                write!(formatter, "`{operation}` cannot write `{target}` over its source `{source}`")
            }
            Self::InvalidPayload { what, detail } => write!(formatter, "the {what} payload is invalid: {detail}"),
            Self::NoSourceCell { operation, reference } => {
                write!(formatter, "`{operation}` found no cell at `{reference}`")
            }
        }
    }
}

/// Why an input failed validation for the format it claims.
#[derive(Debug)]
pub enum FormatInvalidReason {
    /// The bytes are not UTF-8 text.
    NotUtf8,
    /// A structured payload could not be decoded.
    CannotParse {
        /// Upstream parser diagnostic.
        detail: String,
    },
    /// A structured payload could not be encoded.
    CannotSerialize {
        /// Upstream encoder diagnostic.
        detail: String,
    },
    /// The payload names a format this build does not produce.
    UnexpectedTag {
        /// Format tag found in the payload.
        tag: String,
    },
    /// The payload carries a project version this build does not read.
    UnsupportedVersion {
        /// Version declared by the payload.
        version: u64,
    },
    /// The format-native importer refused the bytes.
    ImportFailed {
        /// Upstream importer diagnostic.
        detail: String,
    },
}

impl FormatInvalidReason {
    /// A structured payload could not be decoded.
    pub fn cannot_parse(detail: impl Into<String>) -> Self {
        Self::CannotParse { detail: detail.into() }
    }

    /// A structured payload could not be encoded.
    pub fn cannot_serialize(detail: impl Into<String>) -> Self {
        Self::CannotSerialize { detail: detail.into() }
    }

    /// The payload names a format this build does not produce.
    pub fn unexpected_tag(tag: impl Into<String>) -> Self {
        Self::UnexpectedTag { tag: tag.into() }
    }

    /// The format-native importer refused the bytes.
    pub fn import_failed(detail: impl Into<String>) -> Self {
        Self::ImportFailed { detail: detail.into() }
    }

    /// Stable key written into the published `reason` parameter.
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::NotUtf8 => "not-utf8",
            Self::CannotParse { .. } => "cannot-parse",
            Self::CannotSerialize { .. } => "cannot-serialize",
            Self::UnexpectedTag { .. } => "unexpected-tag",
            Self::UnsupportedVersion { .. } => "unsupported-version",
            Self::ImportFailed { .. } => "import-failed",
        }
    }
}

impl fmt::Display for FormatInvalidReason {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::NotUtf8 => write!(formatter, "the file is not valid UTF-8"),
            Self::CannotParse { detail } => write!(formatter, "the payload cannot be parsed: {detail}"),
            Self::CannotSerialize { detail } => write!(formatter, "the payload cannot be serialized: {detail}"),
            Self::UnexpectedTag { tag } => write!(formatter, "unexpected format tag `{tag}`"),
            Self::UnsupportedVersion { version } => write!(formatter, "unsupported project version {version}"),
            Self::ImportFailed { detail } => write!(formatter, "the bytes cannot be imported: {detail}"),
        }
    }
}

/// Why publishing a file failed.
#[derive(Debug)]
pub enum IoWriteReason {
    /// The file publisher reported an error.
    PublishFailed {
        /// Upstream publisher diagnostic.
        detail: String,
    },
}

impl IoWriteReason {
    /// The file publisher reported an error.
    pub fn publish_failed(detail: impl Into<String>) -> Self {
        Self::PublishFailed { detail: detail.into() }
    }

    /// Stable key written into the published `reason` parameter.
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::PublishFailed { .. } => "publish-failed",
        }
    }
}

impl fmt::Display for IoWriteReason {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::PublishFailed { detail } => write!(formatter, "the file cannot be published: {detail}"),
        }
    }
}

/// Why an engine-level package operation failed.
#[derive(Debug)]
pub enum IoFailureReason {
    /// A written package could not be read back.
    ReadBackFailed {
        /// Upstream reader diagnostic.
        detail: String,
    },
    /// The package lost a sheet on the round trip.
    LostSheet,
    /// The package lost cells on one sheet.
    LostCells {
        /// Sheet that lost cells.
        sheet: String,
        /// Cell count before the round trip.
        expected: usize,
        /// Cell count after the round trip.
        actual: usize,
    },
    /// The package changed the value of one cell.
    ChangedCell {
        /// Sheet that holds the cell.
        sheet: String,
        /// Cell reference, such as `B3`.
        reference: String,
    },
    /// The package lost defined names.
    LostNames {
        /// Name count after the round trip.
        kept: usize,
        /// Name count before the round trip.
        expected: usize,
    },
    /// The package changed a defined name.
    ChangedName {
        /// Defined name that changed.
        name: String,
    },
    /// The format-native exporter refused the project.
    AssembleFailed {
        /// Upstream exporter diagnostic.
        detail: String,
    },
}

impl IoFailureReason {
    /// A written package could not be read back.
    pub fn read_back_failed(detail: impl Into<String>) -> Self {
        Self::ReadBackFailed { detail: detail.into() }
    }

    /// The package lost cells on one sheet.
    pub fn lost_cells(sheet: impl Into<String>, expected: usize, actual: usize) -> Self {
        Self::LostCells { sheet: sheet.into(), expected, actual }
    }

    /// The package changed the value of one cell.
    pub fn changed_cell(sheet: impl Into<String>, reference: impl Into<String>) -> Self {
        Self::ChangedCell { sheet: sheet.into(), reference: reference.into() }
    }

    /// The package lost defined names.
    pub fn lost_names(kept: usize, expected: usize) -> Self {
        Self::LostNames { kept, expected }
    }

    /// The package changed a defined name.
    pub fn changed_name(name: impl Into<String>) -> Self {
        Self::ChangedName { name: name.into() }
    }

    /// The format-native exporter refused the project.
    pub fn assemble_failed(detail: impl Into<String>) -> Self {
        Self::AssembleFailed { detail: detail.into() }
    }

    /// Stable key written into the published `reason` parameter.
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::ReadBackFailed { .. } => "read-back-failed",
            Self::LostSheet => "lost-sheet",
            Self::LostCells { .. } => "lost-cells",
            Self::ChangedCell { .. } => "changed-cell",
            Self::LostNames { .. } => "lost-names",
            Self::ChangedName { .. } => "changed-name",
            Self::AssembleFailed { .. } => "assemble-failed",
        }
    }
}

impl fmt::Display for IoFailureReason {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::ReadBackFailed { detail } => {
                write!(formatter, "the written XLSX package cannot be read back: {detail}")
            }
            Self::LostSheet => write!(formatter, "the written XLSX package lost a sheet"),
            Self::LostCells { sheet, expected, actual } => {
                write!(formatter, "the written XLSX package lost cells on sheet `{sheet}`: expected {expected}, read {actual}")
            }
            Self::ChangedCell { sheet, reference } => {
                write!(formatter, "the written XLSX package changed cell `{reference}` on sheet `{sheet}`")
            }
            Self::LostNames { kept, expected } => {
                write!(formatter, "the written XLSX package kept {kept} of {expected} defined names")
            }
            Self::ChangedName { name } => {
                write!(formatter, "the written XLSX package changed the defined name `{name}`")
            }
            Self::AssembleFailed { detail } => {
                write!(formatter, "failed to assemble the XLSX package: {detail}")
            }
        }
    }
}

/// Stable failure of one binding operation.
///
/// Construction goes through the typed constructors below: each one fixes a
/// stable code and attaches the frozen parameters that code's contract
/// promises, so the binding forwards `code`, `params` and the original OS error
/// instead of re-deriving them from prose. Callers compare `code` and read
/// `params`; they never parse the message.
#[derive(Debug)]
pub struct ServiceError {
    message: String,
    params: ErrorParams,
    source: Option<Box<dyn std::error::Error + Send + Sync>>,
}

impl ServiceError {
    fn build(params: ErrorParams, message: impl Into<String>) -> Self {
        Self { message: message.into(), params, source: None }
    }

    fn source(mut self, error: impl std::error::Error + Send + Sync + 'static) -> Self {
        self.source = Some(Box::new(error));
        self
    }

    /// `session/argument-invalid`: a request parameter was rejected.
    pub fn argument(reason: ArgumentReason) -> Self {
        let param = reason.as_str().to_owned();
        Self::build(ErrorParams::ArgumentInvalid { reason: param }, reason.to_string())
    }

    /// `object/not-found`: the addressed object is absent from the workbook.
    pub fn not_found(kind: ObjectKind, id: &str) -> Self {
        Self::build(
            ErrorParams::NotFound { kind, id: Some(id.to_owned()) },
            format!("`{}` `{id}` does not exist", kind.as_str()),
        )
    }

    /// `object/not-found`: the workbook has no sheet to address at all.
    pub fn no_sheet() -> Self {
        Self::build(ErrorParams::NotFound { kind: ObjectKind::Sheet, id: None }, "the workbook has no sheet")
    }

    /// `workbook/not-found`: no workbook is open for this handle.
    pub fn workbook_not_found() -> Self {
        Self::build(ErrorParams::WorkbookNotFound, "no workbook is open for this handle")
    }

    /// `document/revision-conflict`: the workbook moved past the expected revision.
    pub fn revision_conflict(expected: u64, actual: u64) -> Self {
        Self::build(
            ErrorParams::RevisionConflict { actual, expected: Some(expected) },
            format!("expected revision {expected} but the workbook is at revision {actual}"),
        )
    }

    /// `object/unsupported`: the requested template is not available in this build.
    pub fn template_unavailable(template: &str) -> Self {
        Self::build(
            ErrorParams::Unsupported { operation: "template".to_owned(), name: template.to_owned() },
            format!("template `{template}` is not available; this build starts from `blank`"),
        )
    }

    /// `object/unsupported`: the edit operation name is not implemented.
    pub fn operation_unsupported(operation: &str) -> Self {
        Self::build(
            ErrorParams::Unsupported { operation: "edit operation".to_owned(), name: operation.to_owned() },
            format!("edit operation `{operation}` is not supported"),
        )
    }

    /// `format/invalid`: an input failed validation for the claimed format.
    pub fn invalid(format: &str, reason: FormatInvalidReason) -> Self {
        let param = reason.as_str().to_owned();
        Self::build(
            ErrorParams::FormatInvalid { format: format.to_owned(), reason: param },
            format!("`{format}` input is invalid: {reason}"),
        )
    }

    /// `format/unsupported`: the requested format is not offered by this build.
    pub fn unsupported(format: &str) -> Self {
        Self::build(
            ErrorParams::FormatUnsupported { format: format.to_owned() },
            format!("`{format}` is not supported by this build"),
        )
    }

    /// `io/read`: reading a file failed; the OS error kind is preserved.
    pub fn io_read(path: &Path, error: io::Error) -> Self {
        let kind = format!("{:?}", error.kind());
        Self::build(
            ErrorParams::IoRead { path: path.display().to_string(), kind },
            format!("could not read `{}`: {error}", path.display()),
        )
        .source(error)
    }

    /// `io/write`: publishing a file failed.
    pub fn io_write(path: &Path, reason: IoWriteReason) -> Self {
        Self::build(
            ErrorParams::IoWrite { path: path.display().to_string() },
            format!("could not publish `{}`: {reason}", path.display()),
        )
    }

    /// `io/exists`: the target is present and overwrite was not granted.
    pub fn io_exists(path: &Path) -> Self {
        Self::build(
            ErrorParams::IoExists { path: path.display().to_string() },
            format!("`{}` already exists; pass overwrite to replace it", path.display()),
        )
    }

    /// `io/failure`: an engine-level package failure with no OS error behind it.
    pub fn io(reason: IoFailureReason) -> Self {
        let param = reason.as_str().to_owned();
        Self::build(ErrorParams::IoFailure { reason: param }, reason.to_string())
    }

    /// Stable, comparable code.
    pub fn code(&self) -> &'static str {
        self.params.code()
    }

    /// Human-readable message; never carries cell data.
    pub fn message(&self) -> &str {
        &self.message
    }

    /// Typed per-code parameters, frozen by [`ErrorParams`].
    pub fn params(&self) -> &ErrorParams {
        &self.params
    }

    /// Serialises the frozen parameters for a binding envelope.
    pub fn params_json(&self) -> Value {
        self.params.to_json()
    }
}

impl fmt::Display for ServiceError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "{}: {}", self.code(), self.message)
    }
}

impl std::error::Error for ServiceError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        self.source.as_ref().map(|error| error.as_ref() as &(dyn std::error::Error + 'static))
    }
}
