use arrow::array::{
    ArrayRef, BooleanBuilder, Float64Builder, Int64Builder, StringBuilder,
};
use arrow::datatypes::{DataType, Field, Schema};
use arrow::ipc::reader::FileReader;
use arrow::record_batch::RecordBatch;
use arrow::util::display::{ArrayFormatter, FormatOptions};
use calamine::{
    expand_shared_formula, open_workbook, open_workbook_auto, Data, DataRef, HorizontalAlignment, Reader,
    Style, Xlsx, XlsxFormulaMetadata,
};
use datafusion::dataframe::DataFrameWriteOptions;
use datafusion::datasource::MemTable;
use datafusion::prelude::*;
use quick_xml::events::{BytesStart, Event};
use quick_xml::XmlVersion;
use rust_xlsxwriter::{
    Color as XlsxColor, ConditionalFormatBlank, ConditionalFormatCell, ConditionalFormatCellRule,
    ConditionalFormatError, ConditionalFormatText, ConditionalFormatTextRule, DataValidation,
    DataValidationRule, Format, FormatAlign, FormatBorder, FormatPattern, FormatUnderline,
    Formula, Note, Workbook,
};
use calamine::{TextRotation, VerticalAlignment};
use serde::{Deserialize, Serialize};
use std::collections::HashMap;
use std::error::Error;
use std::fs::File;
use std::io::{BufReader, Read};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::time::{Instant, SystemTime, UNIX_EPOCH};

#[derive(Serialize, Clone)]
pub struct ColumnMeta {
    pub name: String,
    pub data_type: String,
}

#[derive(Serialize)]
pub struct DatasetInfo {
    pub path: String,
    pub columns: Vec<ColumnMeta>,
    pub total_rows: usize,
}

#[derive(Serialize)]
pub struct QueryPageResult {
    pub columns: Vec<ColumnMeta>,
    pub rows: Vec<Vec<String>>,
    pub total_rows: usize,
    pub elapsed_ms: f64,
}

pub fn xlsx_to_record_batch(path: &str) -> Result<RecordBatch, Box<dyn Error + Send + Sync>> {
    let mut workbook = open_workbook_auto(path)?;
    let sheet_names = workbook.sheet_names().to_owned();
    let first_sheet = sheet_names
        .first()
        .ok_or("Workbook has no sheets")?
        .clone();
    let range = workbook.worksheet_range(&first_sheet)?;

    let mut rows = range.rows();
    let header_row = rows.next().ok_or("Worksheet is empty")?;

    let headers: Vec<String> = header_row
        .iter()
        .enumerate()
        .map(|(i, cell)| match cell {
            Data::String(s) if !s.trim().is_empty() => s.trim().to_string(),
            Data::Int(v) => v.to_string(),
            Data::Float(v) => v.to_string(),
            _ => format!("col_{i}"),
        })
        .collect();

    let num_cols = headers.len();
    let data_rows: Vec<Vec<Data>> = rows.map(|r| r.to_vec()).collect();

    let mut col_types = vec![DataType::Int64; num_cols];
    for row in &data_rows {
        for (c, cell) in row.iter().enumerate().take(num_cols) {
            match cell {
                Data::Empty => {}
                Data::Bool(_) => {
                    if col_types[c] == DataType::Int64 {
                        col_types[c] = DataType::Boolean;
                    } else if col_types[c] != DataType::Boolean {
                        col_types[c] = DataType::Utf8;
                    }
                }
                Data::Int(_) => {
                    if col_types[c] == DataType::Boolean {
                        col_types[c] = DataType::Utf8;
                    }
                }
                Data::Float(v) => {
                    if v.fract() != 0.0 {
                        if col_types[c] == DataType::Int64 {
                            col_types[c] = DataType::Float64;
                        } else if col_types[c] != DataType::Float64 {
                            col_types[c] = DataType::Utf8;
                        }
                    }
                }
                _ => {
                    col_types[c] = DataType::Utf8;
                }
            }
        }
    }

    let fields: Vec<Field> = headers
        .iter()
        .zip(col_types.iter())
        .map(|(name, dt)| Field::new(name, dt.clone(), true))
        .collect();
    let schema = Arc::new(Schema::new(fields));

    let mut arrays: Vec<ArrayRef> = Vec::with_capacity(num_cols);
    for (c, dt) in col_types.iter().enumerate() {
        match dt {
            DataType::Int64 => {
                let mut b = Int64Builder::new();
                for row in &data_rows {
                    match row.get(c) {
                        Some(Data::Int(v)) => b.append_value(*v),
                        Some(Data::Float(v)) => b.append_value(*v as i64),
                        Some(Data::Empty) | None => b.append_null(),
                        other => return Err(format!("Unexpected value {other:?}").into()),
                    }
                }
                arrays.push(Arc::new(b.finish()));
            }
            DataType::Float64 => {
                let mut b = Float64Builder::new();
                for row in &data_rows {
                    match row.get(c) {
                        Some(Data::Float(v)) => b.append_value(*v),
                        Some(Data::Int(v)) => b.append_value(*v as f64),
                        Some(Data::Empty) | None => b.append_null(),
                        other => return Err(format!("Unexpected value {other:?}").into()),
                    }
                }
                arrays.push(Arc::new(b.finish()));
            }
            DataType::Boolean => {
                let mut b = BooleanBuilder::new();
                for row in &data_rows {
                    match row.get(c) {
                        Some(Data::Bool(v)) => b.append_value(*v),
                        Some(Data::Empty) | None => b.append_null(),
                        other => return Err(format!("Unexpected value {other:?}").into()),
                    }
                }
                arrays.push(Arc::new(b.finish()));
            }
            _ => {
                let mut b = StringBuilder::new();
                for row in &data_rows {
                    match row.get(c) {
                        Some(Data::String(s)) => b.append_value(s),
                        Some(Data::Int(v)) => b.append_value(v.to_string()),
                        Some(Data::Float(v)) => b.append_value(v.to_string()),
                        Some(Data::Bool(v)) => b.append_value(v.to_string()),
                        Some(Data::DateTime(dt)) => b.append_value(dt.to_string()),
                        Some(Data::DateTimeIso(s)) | Some(Data::DurationIso(s)) => {
                            b.append_value(s)
                        }
                        Some(Data::Error(e)) => b.append_value(format!("{e:?}")),
                        Some(Data::Empty) | None => b.append_null(),
                    }
                }
                arrays.push(Arc::new(b.finish()));
            }
        }
    }

    Ok(RecordBatch::try_new(schema, arrays)?)
}

pub async fn register_dataset(
    ctx: &SessionContext,
    file_path: &str,
) -> Result<DatasetInfo, Box<dyn Error + Send + Sync>> {
    let _ = ctx.deregister_table("data");

    if file_path.ends_with(".parquet") {
        ctx.register_parquet("data", file_path, ParquetReadOptions::default())
            .await?;
    } else if file_path.ends_with(".csv") {
        ctx.register_csv("data", file_path, CsvReadOptions::new())
            .await?;
    } else if file_path.ends_with(".arrow") || file_path.ends_with(".feather") {
        let file = File::open(file_path)?;
        let reader = FileReader::try_new(file, None)?;
        let schema = reader.schema();
        let batches: Vec<RecordBatch> = reader.collect::<Result<_, _>>()?;
        let table = MemTable::try_new(schema, vec![batches])?;
        ctx.register_table("data", Arc::new(table))?;
    } else if file_path.ends_with(".xlsx")
        || file_path.ends_with(".xlsm")
        || file_path.ends_with(".xls")
        || file_path.ends_with(".ods")
    {
        let batch = xlsx_to_record_batch(file_path)?;
        ctx.register_batch("data", batch)?;
    } else {
        return Err("Unsupported format. Use .parquet, .csv, .arrow, .feather, .xlsx, .xlsm, .xls, or .ods".into());
    }

    let df = ctx.sql("SELECT * FROM data").await?;
    let columns = df
        .schema()
        .fields()
        .iter()
        .map(|f| ColumnMeta {
            name: f.name().clone(),
            data_type: format!("{}", f.data_type()),
        })
        .collect();

    let count_batches = ctx.sql("SELECT COUNT(*) FROM data").await?.collect().await?;
    let total_rows = count_batches
        .first()
        .and_then(|b| {
            b.column(0)
                .as_any()
                .downcast_ref::<arrow::array::Int64Array>()
                .map(|a| a.value(0) as usize)
        })
        .unwrap_or(0);

    Ok(DatasetInfo {
        path: file_path.to_string(),
        columns,
        total_rows,
    })
}

pub async fn query_page(
    ctx: &SessionContext,
    sql: &str,
    offset: usize,
    limit: usize,
) -> Result<QueryPageResult, Box<dyn Error + Send + Sync>> {
    let start = Instant::now();
    let clean_sql = sql.trim().trim_end_matches(';');

    let count_sql = format!("SELECT COUNT(*) FROM ({clean_sql}) AS sub");
    let count_batches = ctx.sql(&count_sql).await?.collect().await?;
    let total_rows = count_batches
        .first()
        .and_then(|b| {
            b.column(0)
                .as_any()
                .downcast_ref::<arrow::array::Int64Array>()
                .map(|a| a.value(0) as usize)
        })
        .unwrap_or(0);

    let paged_sql = format!("SELECT * FROM ({clean_sql}) AS sub LIMIT {limit} OFFSET {offset}");
    let df = ctx.sql(&paged_sql).await?;
    let columns: Vec<ColumnMeta> = df
        .schema()
        .fields()
        .iter()
        .map(|f| ColumnMeta {
            name: f.name().clone(),
            data_type: format!("{}", f.data_type()),
        })
        .collect();

    let batches = df.collect().await?;
    let mut rows: Vec<Vec<String>> = Vec::new();
    let fmt_opts = FormatOptions::default();

    for batch in &batches {
        let formatters: Vec<ArrayFormatter> = (0..batch.num_columns())
            .map(|c| ArrayFormatter::try_new(batch.column(c).as_ref(), &fmt_opts))
            .collect::<Result<_, _>>()?;

        for r in 0..batch.num_rows() {
            let mut row = Vec::with_capacity(batch.num_columns());
            for (c, fmt) in formatters.iter().enumerate() {
                if batch.column(c).is_null(r) {
                    row.push(String::new());
                } else {
                    row.push(fmt.value(r).to_string());
                }
            }
            rows.push(row);
        }
    }

    Ok(QueryPageResult {
        columns,
        rows,
        total_rows,
        elapsed_ms: start.elapsed().as_secs_f64() * 1000.0,
    })
}

fn csv_escape(value: &str) -> String {
    if value.contains(',') || value.contains('"') || value.contains('\n') || value.contains('\r') {
        format!("\"{}\"", value.replace('"', "\"\""))
    } else {
        value.to_string()
    }
}


#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(rename_all = "camelCase")]
pub struct MergeRange {
    pub r1: u32,
    pub c1: u32,
    pub r2: u32,
    pub c2: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetCellStyle {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strikethrough: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub align: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bg: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub num_fmt: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub decimals: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_top: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_right: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_bottom: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_left: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub valign: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub indent: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rotation: Option<i16>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shrink: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub locked: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_family: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f64>,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(rename_all = "camelCase")]
pub struct CellValidation {
    #[serde(rename = "type", default)]
    pub kind: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub allow_blank: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub values: Option<Vec<String>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub min: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub max: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub message: Option<String>,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(rename_all = "camelCase")]
pub struct CfRule {
    #[serde(default)]
    pub id: String,
    #[serde(default)]
    pub op: String,
    #[serde(default)]
    pub value: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub value2: Option<String>,
    #[serde(default)]
    pub bg: String,
    #[serde(default)]
    pub color: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub scope: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(rename_all = "camelCase")]
pub struct NamedRange {
    pub name: String,
    pub refers_to: String,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookData {
    pub sheets: Vec<SheetData>,
    #[serde(default)]
    pub named_ranges: Vec<NamedRange>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookSummary {
    pub sheets: Vec<String>,
    #[serde(default)]
    pub named_ranges: Vec<NamedRange>,
    /// Index of the workbook's active tab (`activeTab` in workbook.xml).
    #[serde(default)]
    pub active_sheet_index: usize,
    /// Things present in the source file that Sheet Desktop cannot write back
    /// faithfully. The UI surfaces these before overwriting the original file.
    #[serde(default)]
    pub compatibility_warnings: Vec<String>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookOpenData {
    pub summary: WorkbookSummary,
    pub sheet_index: usize,
    pub sheet: SheetData,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeriesData {
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub categories: Vec<String>,
    #[serde(default)]
    pub values: Vec<Option<f64>>,
    #[serde(default)]
    pub x_values: Vec<Option<f64>>,
    #[serde(default)]
    pub color: String,
    #[serde(default)]
    pub category_ref: String,
    #[serde(default)]
    pub value_ref: String,
    #[serde(default)]
    pub x_ref: String,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct EmbeddedChart {
    #[serde(default)]
    pub chart_type: String,
    #[serde(default)]
    pub title: String,
    #[serde(default)]
    pub grouping: String,
    #[serde(default)]
    pub legend: bool,
    #[serde(default)]
    pub series: Vec<ChartSeriesData>,
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub from_col: u32,
    #[serde(default)]
    pub from_row: u32,
    #[serde(default)]
    pub to_col: u32,
    #[serde(default)]
    pub to_row: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct EmbeddedImage {
    #[serde(default)]
    pub name: String,
    #[serde(default)]
    pub mime: String,
    #[serde(default)]
    pub data_url: String,
    #[serde(default)]
    pub from_col: u32,
    #[serde(default)]
    pub from_row: u32,
    #[serde(default)]
    pub to_col: u32,
    #[serde(default)]
    pub to_row: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct PageSetup {
    #[serde(default = "default_page_orientation")]
    pub orientation: String,
    #[serde(default = "default_page_paper")]
    pub paper: String,
    #[serde(default = "default_page_margins")]
    pub margins: String,
    #[serde(default)]
    pub header: String,
    #[serde(default)]
    pub footer: String,
    #[serde(default)]
    pub print_gridlines: bool,
    #[serde(default)]
    pub print_headings: bool,
    #[serde(default)]
    pub repeat_header_row: bool,
    #[serde(default)]
    pub print_area: String,
    #[serde(default = "default_page_scale")]
    pub scale: u32,
}

fn default_page_orientation() -> String {
    "portrait".to_string()
}

fn default_page_paper() -> String {
    "A4".to_string()
}

fn default_page_margins() -> String {
    "normal".to_string()
}

fn default_page_scale() -> u32 {
    100
}

impl Default for PageSetup {
    fn default() -> Self {
        Self {
            orientation: default_page_orientation(),
            paper: default_page_paper(),
            margins: default_page_margins(),
            header: String::new(),
            footer: String::new(),
            print_gridlines: false,
            print_headings: false,
            repeat_header_row: false,
            print_area: String::new(),
            scale: default_page_scale(),
        }
    }
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetData {
    pub name: String,
    #[serde(default)]
    pub columns: Vec<String>,
    #[serde(default)]
    pub rows: Vec<Vec<String>>,
    #[serde(default)]
    pub formulas: HashMap<String, String>,
    #[serde(default)]
    pub styles: HashMap<String, SheetCellStyle>,
    #[serde(default)]
    pub merges: Vec<MergeRange>,
    #[serde(default)]
    pub col_widths: HashMap<String, f64>,
    #[serde(default)]
    pub row_heights: HashMap<String, f64>,
    #[serde(default)]
    pub hidden_cols: Vec<String>,
    #[serde(default)]
    pub hidden_rows: Vec<u32>,
    #[serde(default)]
    pub notes: HashMap<String, String>,
    #[serde(default)]
    pub validations: HashMap<String, CellValidation>,
    #[serde(default)]
    pub cf_rules: Vec<CfRule>,
    #[serde(default)]
    pub freeze_cols: u32,
    #[serde(default)]
    pub freeze_rows: u32,
    #[serde(default)]
    pub protected: bool,
    #[serde(default)]
    pub row_aligned: bool,
    #[serde(default)]
    pub page_setup: PageSetup,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub charts: Vec<EmbeddedChart>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub images: Vec<EmbeddedImage>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tables: Vec<SheetTable>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub pivot_tables: Vec<SheetPivotTable>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub sparklines: Vec<SheetSparkline>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub slicers: Vec<SheetSlicer>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub timelines: Vec<SheetTimeline>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub text_boxes: Vec<SheetTextBox>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub shapes: Vec<SheetShape>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub checkboxes: Vec<SheetCheckbox>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub form_controls: Vec<SheetFormControl>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub symbols: Vec<SheetSymbol>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub drawings: Vec<SheetDrawing>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetTable {
    pub id: String,
    pub name: String,
    pub r#ref: String,
    pub style_id: String,
    pub has_header: bool,
    #[serde(default)]
    pub columns: Vec<String>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetPivotTable {
    pub id: String,
    pub name: String,
    pub source_ref: String,
    pub location_ref: String,
    #[serde(default)]
    pub rows: Vec<String>,
    #[serde(default)]
    pub columns: Vec<String>,
    #[serde(default)]
    pub values: Vec<String>,
    #[serde(default)]
    pub filters: Vec<String>,
    #[serde(default)]
    pub output: Vec<Vec<String>>,
    #[serde(default)]
    pub output_columns: Vec<String>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetSparkline {
    pub id: String,
    #[serde(rename = "type")]
    pub kind: String,
    pub data_ref: String,
    pub location_ref: String,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetSlicer {
    pub id: String,
    pub name: String,
    pub source: String,
    pub field: String,
    #[serde(default)]
    pub items: Vec<String>,
    pub from_col: u32,
    pub from_row: u32,
    pub to_col: u32,
    pub to_row: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetTimeline {
    pub id: String,
    pub name: String,
    pub source: String,
    pub field: String,
    pub from_col: u32,
    pub from_row: u32,
    pub to_col: u32,
    pub to_row: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetTextBox {
    pub id: String,
    pub text: String,
    pub from_col: u32,
    pub from_row: u32,
    pub to_col: u32,
    pub to_row: u32,
    #[serde(default)]
    pub style: HashMap<String, String>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetShape {
    pub id: String,
    pub kind: String,
    pub from_col: u32,
    pub from_row: u32,
    pub to_col: u32,
    pub to_row: u32,
    #[serde(default)]
    pub style: HashMap<String, String>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetCheckbox {
    pub id: String,
    pub checked: bool,
    pub row: u32,
    pub col: u32,
    #[serde(default)]
    pub label: Option<String>,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetFormControl {
    pub id: String,
    pub kind: String,
    pub label: String,
    pub from_col: u32,
    pub from_row: u32,
    pub to_col: u32,
    pub to_row: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetSymbol {
    pub id: String,
    pub ch: String,
    pub row: u32,
    pub col: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetDrawing {
    pub id: String,
    pub tool: String,
    pub color: String,
    pub width: f64,
    #[serde(default)]
    pub points: Vec<SheetPoint>,
    pub sheet_idx: u32,
}

#[derive(Serialize, Deserialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SheetPoint {
    pub x: f64,
    pub y: f64,
}

fn col_index_to_letter(mut idx: usize) -> String {
    let mut out = String::new();
    loop {
        out.insert(0, (b'A' + (idx % 26) as u8) as char);
        if idx < 26 {
            break;
        }
        idx = idx / 26 - 1;
    }
    out
}

fn letter_to_col_index(s: &str) -> Option<usize> {
    let trimmed = s.trim();
    if trimmed.is_empty() || !trimmed.chars().all(|c| c.is_ascii_alphabetic()) {
        return None;
    }
    let mut value = 0usize;
    for c in trimmed.chars().map(|c| c.to_ascii_uppercase()) {
        value = value * 26 + (c as usize - 'A' as usize + 1);
    }
    value.checked_sub(1)
}

fn cell_key(row: u32, col: u32) -> String {
    format!("{row}_{col}")
}

fn parse_cell_key(key: &str) -> Option<(u32, u32)> {
    let (r, c) = key.split_once('_')?;
    Some((r.parse().ok()?, c.parse().ok()?))
}

fn parse_a1_bytes(s: &[u8]) -> Option<(u32, u32)> {
    let mut col: u32 = 0;
    let mut row: u32 = 0;
    let mut has_col = false;
    let mut has_row = false;
    for &b in s {
        if b == b'$' {
            continue;
        }
        if b.is_ascii_alphabetic() && !has_row {
            let upper = b.to_ascii_uppercase();
            col = col.checked_mul(26)?.checked_add((upper - b'A' + 1) as u32)?;
            has_col = true;
        } else if b.is_ascii_digit() {
            row = row.checked_mul(10)?.checked_add((b - b'0') as u32)?;
            has_row = true;
        } else {
            return None;
        }
    }
    if !has_col || !has_row || row == 0 || col == 0 {
        return None;
    }
    Some((row - 1, col - 1))
}

fn parse_a1(s: &str) -> Option<(u32, u32)> {
    parse_a1_bytes(s.as_bytes())
}

fn attr_u32_raw(value: &str) -> Option<u32> {
    value.trim().parse::<u32>().ok()
}

fn attr_f64_raw(value: &str) -> Option<f64> {
    value.trim().parse::<f64>().ok()
}

fn attr_bool_raw(value: &str) -> bool {
    matches!(value.trim(), "1" | "true" | "TRUE" | "on")
}

fn normalize_formula(f: &str) -> String {
    let trimmed = f.trim();
    if trimmed.is_empty() {
        String::new()
    } else if trimmed.starts_with('=') {
        trimmed.to_string()
    } else {
        format!("={trimmed}")
    }
}

fn data_to_string(cell: &Data) -> String {
    match cell {
        Data::String(s) => s.clone(),
        Data::Int(v) => v.to_string(),
        Data::Float(v) => {
            if v.fract() == 0.0 {
                format!("{}", *v as i64)
            } else {
                v.to_string()
            }
        }
        Data::Bool(v) => v.to_string(),
        Data::DateTime(dt) => format!("{}", dt),
        Data::DateTimeIso(s) | Data::DurationIso(s) => s.clone(),
        Data::Empty => String::new(),
        Data::Error(e) => format!("{e:?}"),
    }
}

fn color_hex(color: &calamine::Color) -> String {
    color.to_string().to_lowercase()
}

fn count_number_decimals(code: &str) -> u8 {
    let mut in_quotes = false;
    let bytes = code.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch == '"' {
            in_quotes = !in_quotes;
            i += 1;
            continue;
        }
        if !in_quotes && ch == '.' {
            let mut zeros = 0u8;
            let mut j = i + 1;
            while j < bytes.len() && matches!(bytes[j] as char, '0' | '#') {
                zeros = zeros.saturating_add(1);
                j += 1;
            }
            if zeros > 0 || j > i + 1 {
                return zeros;
            }
        }
        i += 1;
    }
    0
}

fn canonical_zero_places(raw: &str) -> Option<u8> {
    if raw == "0" {
        return Some(0);
    }
    let frac = raw.strip_prefix("0.")?;
    if !frac.is_empty() && frac.bytes().all(|b| b == b'0') {
        Some(frac.len().min(u8::MAX as usize) as u8)
    } else {
        None
    }
}

fn canonical_grouped_places(raw: &str) -> Option<u8> {
    let rest = raw.strip_prefix("#,##0")?;
    if rest.is_empty() {
        return Some(0);
    }
    let frac = rest.strip_prefix('.')?;
    if !frac.is_empty() && frac.bytes().all(|b| b == b'0') {
        Some(frac.len().min(u8::MAX as usize) as u8)
    } else {
        None
    }
}

fn number_format_meta(fmt: &calamine::NumberFormat) -> Option<(String, Option<u8>)> {
    let code = fmt.format_code.trim();
    let lower = code.to_ascii_lowercase();
    if code == "@" {
        return Some(("text".to_string(), None));
    }
    if !lower.is_empty() && lower != "general" && lower != "@" {
        // Recognize only canonical built-in format codes. Everything else is a
        // custom format code and must be preserved verbatim so the frontend can
        // render it and round-trip it without loss.
        if let Some(base) = code.strip_suffix('%') {
            if let Some(decimals) = canonical_zero_places(base) {
                return Some(("percent".to_string(), Some(decimals)));
            }
        }
        let upper = code.to_ascii_uppercase();
        if let Some(base) = upper
            .strip_suffix("E+00")
            .or_else(|| upper.strip_suffix("E-00"))
        {
            if let Some(decimals) = canonical_zero_places(base) {
                return Some(("scientific".to_string(), Some(decimals)));
            }
        }
        for symbol in ["$", "€", "£", "¥"] {
            if let Some(rest) = code.strip_prefix(symbol) {
                if let Some(decimals) = canonical_grouped_places(rest) {
                    return Some(("currency".to_string(), Some(decimals)));
                }
            }
        }
        if let Some(decimals) = canonical_grouped_places(code) {
            return Some(("comma".to_string(), Some(decimals)));
        }
        if code.eq_ignore_ascii_case("m/d/yyyy") {
            return Some(("date".to_string(), None));
        }
        if code.eq_ignore_ascii_case("hh:mm:ss") {
            return Some(("time".to_string(), None));
        }
    }
    match fmt.format_id {
        Some(3) => Some(("comma".to_string(), Some(0))),
        Some(4) => Some(("comma".to_string(), Some(2))),
        Some(5 | 6) => Some(("currency".to_string(), Some(0))),
        Some(7 | 8) => Some(("currency".to_string(), Some(2))),
        Some(9) => Some(("percent".to_string(), Some(0))),
        Some(10) => Some(("percent".to_string(), Some(2))),
        Some(11) => Some(("scientific".to_string(), Some(2))),
        Some(14..=17) => Some(("date".to_string(), None)),
        Some(18..=22) => Some(("time".to_string(), None)),
        _ => {
            if !lower.is_empty() && lower != "general" && code != "@" {
                Some((code.to_string(), Some(count_number_decimals(code))))
            } else {
                None
            }
        }
    }
}

fn calamine_style_to_meta(style: &Style) -> Option<SheetCellStyle> {
    let mut meta = SheetCellStyle::default();
    if let Some(font) = &style.font {
        if font.is_bold() {
            meta.bold = Some(true);
        }
        if font.is_italic() {
            meta.italic = Some(true);
        }
        if font.has_underline() {
            meta.underline = Some(true);
        }
        if font.has_strikethrough() {
            meta.strikethrough = Some(true);
        }
        if let Some(name) = &font.name {
            if !name.is_empty() {
                meta.font_family = Some(name.clone());
            }
        }
        if let Some(size) = font.size {
            if size > 0.0 {
                let px = size * 4.0 / 3.0;
                meta.font_size = Some((px * 100.0).round() / 100.0);
            }
        }
        if let Some(color) = font.color {
            meta.color = Some(color_hex(&color));
        }
    }
    if let Some(fill) = &style.fill {
        if fill.is_visible() {
            if let Some(color) = fill.get_color() {
                meta.bg = Some(color_hex(&color));
            }
        }
    }
    if let Some(borders) = &style.borders {
        let left = borders.left.is_visible();
        let right = borders.right.is_visible();
        let top = borders.top.is_visible();
        let bottom = borders.bottom.is_visible();
        let diagonal = borders.diagonal_down.is_visible() || borders.diagonal_up.is_visible();
        if left || right || top || bottom || diagonal {
            meta.border_left = Some(left);
            meta.border_right = Some(right);
            meta.border_top = Some(top);
            meta.border_bottom = Some(bottom);
            if left && right && top && bottom {
                meta.border = Some(true);
            }
        }
    }
    if let Some(alignment) = &style.alignment {
        match alignment.horizontal {
            HorizontalAlignment::Left
            | HorizontalAlignment::Justify
            | HorizontalAlignment::Distributed
            | HorizontalAlignment::Fill => meta.align = Some("left".to_string()),
            HorizontalAlignment::Center | HorizontalAlignment::CenterContinuous => {
                meta.align = Some("center".to_string())
            }
            HorizontalAlignment::Right => meta.align = Some("right".to_string()),
            HorizontalAlignment::General => {}
            _ => {}
        }
        match alignment.vertical {
            VerticalAlignment::Top => meta.valign = Some("top".to_string()),
            VerticalAlignment::Center => meta.valign = Some("middle".to_string()),
            VerticalAlignment::Bottom => meta.valign = Some("bottom".to_string()),
            _ => {}
        }
        match alignment.text_rotation {
            TextRotation::Degrees(degrees) => {
                let angle = if degrees <= 90 {
                    degrees as i16
                } else if degrees <= 180 {
                    -((degrees - 90) as i16)
                } else {
                    0
                };
                if angle != 0 {
                    meta.rotation = Some(angle);
                }
            }
            TextRotation::Stacked => meta.rotation = Some(270),
            _ => {}
        }
        if let Some(indent) = alignment.indent {
            if indent > 0 {
                meta.indent = Some(indent);
            }
        }
        if alignment.shrink_to_fit {
            meta.shrink = Some(true);
        }
        if alignment.wrap_text {
            meta.wrap = Some(true);
        }
    }
    if let Some(fmt) = &style.number_format {
        if let Some((kind, decimals)) = number_format_meta(fmt) {
            meta.num_fmt = Some(kind);
            meta.decimals = decimals;
        }
    }
    if let Some(protection) = &style.protection {
        if !protection.locked {
            meta.locked = Some(false);
        }
    }
    if meta == SheetCellStyle::default() {
        None
    } else {
        Some(meta)
    }
}

fn parse_hex_color(s: &str) -> Option<XlsxColor> {
    let h = s.trim().trim_start_matches('#');
    let hex = match h.len() {
        3 => h.chars().flat_map(|c| [c, c]).collect::<String>(),
        6 => h.to_string(),
        8 => h[2..].to_string(),
        _ => return None,
    };
    u32::from_str_radix(&hex, 16)
        .ok()
        .filter(|v| *v <= 0x00FF_FFFF)
        .map(XlsxColor::RGB)
}

fn decimal_places_suffix(decimals: usize) -> String {
    if decimals == 0 {
        String::new()
    } else {
        format!(".{}", "0".repeat(decimals.min(10)))
    }
}

fn style_to_format(style: &SheetCellStyle) -> Format {
    let mut format = Format::new();
    if style.bold == Some(true) {
        format = format.set_bold();
    }
    if style.italic == Some(true) {
        format = format.set_italic();
    }
    if style.underline == Some(true) {
        format = format.set_underline(FormatUnderline::Single);
    }
    if style.strikethrough == Some(true) {
        format = format.set_font_strikethrough();
    }
    if let Some(align) = style.align.as_deref() {
        match align {
            "left" => format = format.set_align(FormatAlign::Left),
            "center" => format = format.set_align(FormatAlign::Center),
            "right" => format = format.set_align(FormatAlign::Right),
            _ => {}
        }
    }
    if let Some(color) = style.color.as_deref().and_then(parse_hex_color) {
        format = format.set_font_color(color);
    }
    if let Some(bg) = style.bg.as_deref().and_then(parse_hex_color) {
        format = format
            .set_pattern(FormatPattern::Solid)
            .set_background_color(bg);
    }
    if style.wrap == Some(true) {
        format = format.set_text_wrap();
    }
    if style.border == Some(true) {
        format = format.set_border(FormatBorder::Thin);
    }
    let side_border = |on: bool| if on { FormatBorder::Thin } else { FormatBorder::None };
    if let Some(top) = style.border_top {
        format = format.set_border_top(side_border(top));
    }
    if let Some(right) = style.border_right {
        format = format.set_border_right(side_border(right));
    }
    if let Some(bottom) = style.border_bottom {
        format = format.set_border_bottom(side_border(bottom));
    }
    if let Some(left) = style.border_left {
        format = format.set_border_left(side_border(left));
    }
    if let Some(valign) = style.valign.as_deref() {
        match valign {
            "top" => format = format.set_align(FormatAlign::Top),
            "middle" | "center" => format = format.set_align(FormatAlign::VerticalCenter),
            "bottom" => format = format.set_align(FormatAlign::Bottom),
            _ => {}
        }
    }
    if let Some(indent) = style.indent {
        if indent > 0 {
            format = format.set_indent(indent);
        }
    }
    if let Some(rotation) = style.rotation {
        if rotation == 270 || (-90..=90).contains(&rotation) {
            format = format.set_rotation(rotation);
        }
    }
    if style.shrink == Some(true) {
        format = format.set_shrink();
    }
    if let Some(num_fmt) = style.num_fmt.as_deref() {
        let decimals = style.decimals.unwrap_or(2) as usize;
        let suffix = decimal_places_suffix(decimals);
        let code = match num_fmt {
            "currency" => format!("$#,##0{suffix}"),
            "percent" => format!("0{suffix}%"),
            "comma" => format!("#,##0{suffix}"),
            "scientific" => format!("0{suffix}E+00"),
            "date" => "m/d/yyyy".to_string(),
            "time" => "hh:mm:ss".to_string(),
            "text" => "@".to_string(),
            "general" => String::new(),
            _ => {
                if num_fmt.eq_ignore_ascii_case("general") {
                    String::new()
                } else {
                    num_fmt.trim().to_string()
                }
            }
        };
        if !code.is_empty() {
            format = format.set_num_format(code);
        }
    }
    if style.locked == Some(false) {
        format = format.set_unlocked();
    } else if style.locked == Some(true) {
        format = format.set_locked();
    }
    if let Some(name) = style.font_family.as_deref() {
        if !name.trim().is_empty() {
            format = format.set_font_name(name.trim());
        }
    }
    if let Some(size) = style.font_size {
        if size > 0.0 {
            format = format.set_font_size((size * 0.75).clamp(1.0, 409.0));
        }
    }
    format
}

#[derive(Default, Clone, Debug)]
struct SheetExtras {
    col_widths: HashMap<u32, f64>,
    /// Columns whose width was explicitly set (`customWidth`/`hidden`). Only these
    /// expand the imported column count; widths for untouched default-width columns
    /// are kept only for columns that already exist in the sheet data.
    explicit_col_widths: Vec<u32>,
    row_heights: HashMap<u32, f64>,
    hidden_cols: Vec<u32>,
    hidden_rows: Vec<u32>,
    notes: HashMap<String, String>,
    validations: HashMap<String, CellValidation>,
    cf_rules: Vec<CfRule>,
    freeze_cols: u32,
    freeze_rows: u32,
    protected: bool,
    page_setup: PageSetup,
    merges: Vec<MergeRange>,
    style_cells: Vec<(u32, u32, usize)>,
    charts: Vec<EmbeddedChart>,
    images: Vec<EmbeddedImage>,
    tables: Vec<SheetTable>,
    pivot_tables: Vec<SheetPivotTable>,
    sparklines: Vec<SheetSparkline>,
    slicers: Vec<SheetSlicer>,
    timelines: Vec<SheetTimeline>,
    text_boxes: Vec<SheetTextBox>,
    shapes: Vec<SheetShape>,
    checkboxes: Vec<SheetCheckbox>,
    form_controls: Vec<SheetFormControl>,
    symbols: Vec<SheetSymbol>,
    drawings: Vec<SheetDrawing>,
}

#[derive(Default, Clone, Debug)]
struct DxfStyle {
    bg: Option<String>,
    color: Option<String>,
    bold: Option<bool>,
    italic: Option<bool>,
}

fn dxf_flag_enabled(e: &BytesStart<'_>) -> bool {
    match attr_value(e, "val") {
        Some(v) => {
            let t = v.trim();
            !(t == "0" || t.eq_ignore_ascii_case("false") || t.eq_ignore_ascii_case("none"))
        }
        None => true,
    }
}

fn xlsx_rgb_to_hex(raw: &str) -> Option<String> {
    let v = raw.trim();
    let hex = match v.len() {
        8 => &v[2..],
        6 => v,
        _ => return None,
    };
    if hex.len() == 6 && hex.chars().all(|c| c.is_ascii_hexdigit()) {
        Some(format!("#{}", hex.to_ascii_lowercase()))
    } else {
        None
    }
}

fn read_xlsx_dxfs(zip: &mut zip::ZipArchive<File>) -> Vec<DxfStyle> {
    let Some(styles_xml) = zip_text(zip, "xl/styles.xml") else {
        return Vec::new();
    };
    let mut out: Vec<DxfStyle> = Vec::new();
    let mut reader = quick_xml::Reader::from_str(&styles_xml);
    let mut in_dxfs = false;
    let mut in_font = false;
    let mut in_fill = false;
    let mut fill_fg: Option<String> = None;
    let mut fill_bg: Option<String> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                "dxfs" => in_dxfs = true,
                "dxf" if in_dxfs => out.push(DxfStyle::default()),
                "font" if in_dxfs => in_font = true,
                "fill" if in_dxfs => {
                    in_fill = true;
                    fill_fg = None;
                    fill_bg = None;
                }
                "b" if in_dxfs && in_font => {
                    if dxf_flag_enabled(&e) {
                        if let Some(style) = out.last_mut() {
                            style.bold = Some(true);
                        }
                    }
                }
                "i" if in_dxfs && in_font => {
                    if dxf_flag_enabled(&e) {
                        if let Some(style) = out.last_mut() {
                            style.italic = Some(true);
                        }
                    }
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                "dxf" if in_dxfs && !in_font && !in_fill => out.push(DxfStyle::default()),
                "b" if in_dxfs && in_font => {
                    if dxf_flag_enabled(&e) {
                        if let Some(style) = out.last_mut() {
                            style.bold = Some(true);
                        }
                    }
                }
                "i" if in_dxfs && in_font => {
                    if dxf_flag_enabled(&e) {
                        if let Some(style) = out.last_mut() {
                            style.italic = Some(true);
                        }
                    }
                }
                "color" if in_dxfs && in_font => {
                    let hex = attr_value(&e, "rgb").as_deref().and_then(xlsx_rgb_to_hex);
                    if let (Some(style), Some(hex)) = (out.last_mut(), hex) {
                        style.color = Some(hex);
                    }
                }
                "fgColor" if in_dxfs && in_fill => {
                    fill_fg = attr_value(&e, "rgb").as_deref().and_then(xlsx_rgb_to_hex);
                }
                "bgColor" if in_dxfs && in_fill => {
                    fill_bg = attr_value(&e, "rgb").as_deref().and_then(xlsx_rgb_to_hex);
                }
                _ => {}
            },
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                "font" => in_font = false,
                "fill" => {
                    in_fill = false;
                    if let Some(style) = out.last_mut() {
                        style.bg = fill_bg.take().or_else(|| fill_fg.take());
                    }
                }
                "dxfs" => in_dxfs = false,
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    out
}

fn parse_dv_list(raw: &str) -> Vec<String> {
    let s = raw.trim();
    if s.len() >= 2 && s.starts_with('"') && s.ends_with('"') {
        let inner = &s[1..s.len() - 1];
        let mut out = Vec::new();
        let mut cur = String::new();
        let mut chars = inner.chars().peekable();
        while let Some(ch) = chars.next() {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    cur.push('"');
                    chars.next();
                } else {
                    cur.push('"');
                }
            } else if ch == ',' {
                out.push(cur.trim().to_string());
                cur.clear();
            } else {
                cur.push(ch);
            }
        }
        out.push(cur.trim().to_string());
        out.retain(|v| !v.is_empty());
        out
    } else {
        Vec::new()
    }
}

struct RawDv {
    sqref: String,
    kind: String,
    operator: Option<String>,
    allow_blank: bool,
    message: Option<String>,
    formula1: Option<String>,
    formula2: Option<String>,
}

fn expand_sqref_cells(sqref: &str) -> Vec<(u32, u32)> {
    let mut cells = Vec::new();
    for token in sqref.split_whitespace() {
        let token = token.replace('$', "");
        if token.is_empty() {
            continue;
        }
        let (a, b) = match token.split_once(':') {
            Some((x, y)) => (x, y),
            None => (token.as_str(), token.as_str()),
        };
        let (Some((r1, c1)), Some((r2, c2))) = (parse_a1(a), parse_a1(b)) else {
            continue;
        };
        let (r_lo, r_hi) = (r1.min(r2), r1.max(r2));
        let (c_lo, c_hi) = (c1.min(c2), c1.max(c2));
        for r in r_lo..=r_hi {
            for c in c_lo..=c_hi {
                cells.push((r, c));
                if cells.len() >= 2_000 {
                    return cells;
                }
            }
        }
    }
    cells
}

fn finalize_raw_dv(raw: RawDv, out: &mut HashMap<String, CellValidation>) {
    if raw.sqref.trim().is_empty() {
        return;
    }
    let allow_blank = Some(raw.allow_blank);
    let (kind, values, min, max) = match raw.kind.as_str() {
        "list" => {
            let vals = raw
                .formula1
                .as_deref()
                .map(parse_dv_list)
                .unwrap_or_default();
            ("list".to_string(), Some(vals), None, None)
        }
        "decimal" | "whole" => {
            let op = raw.operator.as_deref().unwrap_or("between");
            let f1 = raw
                .formula1
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok());
            let f2 = raw
                .formula2
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok());
            match op {
                "between" => ("number".to_string(), None, f1, f2),
                "greaterThanOrEqual" | "greaterThan" => ("number".to_string(), None, f1, None),
                "lessThanOrEqual" | "lessThan" => ("number".to_string(), None, None, f1),
                _ => return,
            }
        }
        "textLength" => {
            let op = raw.operator.as_deref().unwrap_or("between");
            let f1 = raw
                .formula1
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok());
            let f2 = raw
                .formula2
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok());
            match op {
                "between" => ("text".to_string(), None, f1, f2),
                "greaterThanOrEqual" | "greaterThan" => ("text".to_string(), None, f1, None),
                "lessThanOrEqual" | "lessThan" => ("text".to_string(), None, None, f1),
                _ => return,
            }
        }
        _ => return,
    };
    let validation = CellValidation {
        kind,
        allow_blank,
        values,
        min,
        max,
        message: raw.message,
    };
    for (r, c) in expand_sqref_cells(&raw.sqref) {
        out.insert(cell_key(r, c), validation.clone());
    }
}

fn parse_cf_formula_value(raw: &str) -> String {
    let s = raw.trim();
    if s.len() >= 2 && s.starts_with('"') && s.ends_with('"') {
        s[1..s.len() - 1].replace("\"\"", "\"")
    } else {
        s.to_string()
    }
}

fn sqref_to_scope(sqref: &str) -> Option<String> {
    let mut parts = Vec::new();
    for token in sqref.split_whitespace() {
        let token = token.replace('$', "");
        let (a, b) = match token.split_once(':') {
            Some((x, y)) => (x, y),
            None => (token.as_str(), token.as_str()),
        };
        let (Some((r1, c1)), Some((r2, c2))) = (parse_a1(a), parse_a1(b)) else {
            continue;
        };
        let (r_lo, r_hi) = (r1.min(r2), r1.max(r2));
        let (c_lo, c_hi) = (c1.min(c2), c1.max(c2));
        if r_lo == 0 && c_lo == 0 && r_hi >= 1_048_575 && c_hi >= 16_383 {
            return None;
        }
        if r_lo == 0 && r_hi >= 1_048_575 {
            parts.push(format!(
                "{}:{}",
                col_index_to_letter(c_lo as usize),
                col_index_to_letter(c_hi as usize)
            ));
        } else if c_lo == 0 && c_hi >= 16_383 {
            parts.push(format!("{}:{}", r_lo + 1, r_hi + 1));
        } else if r_lo == r_hi && c_lo == c_hi {
            parts.push(format!(
                "{}{}",
                col_index_to_letter(c_lo as usize),
                r_lo + 1
            ));
        } else {
            parts.push(format!(
                "{}{}:{}{}",
                col_index_to_letter(c_lo as usize),
                r_lo + 1,
                col_index_to_letter(c_hi as usize),
                r_hi + 1
            ));
        }
    }
    if parts.is_empty() {
        None
    } else {
        Some(parts.join(" "))
    }
}

struct RawCf {
    cf_type: String,
    operator: Option<String>,
    dxf_id: Option<usize>,
    text: Option<String>,
    scope: Option<String>,
    formulas: Vec<String>,
}

fn cf_text_from_formula(kind: &str, formula: &str) -> Option<String> {
    match kind {
        "containsText" | "notContainsText" => {
            let start = formula.find("SEARCH(\"")? + "SEARCH(\"".len();
            let rest = &formula[start..];
            let end = rest.find("\",")?;
            Some(rest[..end].replace("\"\"", "\""))
        }
        "beginsWith" | "endsWith" => {
            let eq = formula.rfind("=\"")?;
            let rest = formula.get(eq + 2..)?;
            let body = rest.strip_suffix('"')?;
            Some(body.replace("\"\"", "\""))
        }
        _ => None,
    }
}

fn convert_raw_cf(raw: RawCf, dxfs: &[DxfStyle], counter: &mut usize) -> Option<CfRule> {
    let text_value = |kind: &str| -> Option<String> {
        raw.text
            .clone()
            .filter(|t| !t.is_empty() || kind == "containsText")
            .or_else(|| raw.formulas.first().and_then(|f| cf_text_from_formula(kind, f)))
    };
    let (op, value, value2) = match raw.cf_type.as_str() {
        "cellIs" => {
            let op = match raw.operator.as_deref()? {
                "greaterThan" => "gt",
                "greaterThanOrEqual" => "gte",
                "lessThan" => "lt",
                "lessThanOrEqual" => "lte",
                "equal" => "eq",
                "notEqual" => "neq",
                "between" => "between",
                "notBetween" => "notBetween",
                _ => return None,
            };
            let value = parse_cf_formula_value(raw.formulas.first()?);
            let value2 = if matches!(op, "between" | "notBetween") {
                Some(parse_cf_formula_value(raw.formulas.get(1)?))
            } else {
                None
            };
            (op, value, value2)
        }
        "containsText" => ("contains", text_value("containsText")?, None),
        "notContainsText" => ("notContains", text_value("notContainsText")?, None),
        "beginsWith" => ("beginsWith", text_value("beginsWith")?, None),
        "endsWith" => ("endsWith", text_value("endsWith")?, None),
        "containsBlanks" => ("blank", String::new(), None),
        "notContainsBlanks" => ("notBlank", String::new(), None),
        "containsErrors" => ("error", String::new(), None),
        "notContainsErrors" => ("notError", String::new(), None),
        _ => return None,
    };
    let dxf = raw.dxf_id.and_then(|i| dxfs.get(i));
    let bg = dxf
        .and_then(|d| d.bg.clone())
        .unwrap_or_else(|| "#fff2cc".to_string());
    let color = dxf
        .and_then(|d| d.color.clone())
        .unwrap_or_else(|| "#7a5a00".to_string());
    let bold = dxf.and_then(|d| d.bold).filter(|v| *v);
    let italic = dxf.and_then(|d| d.italic).filter(|v| *v);
    *counter += 1;
    Some(CfRule {
        id: format!("cf-{}", *counter),
        op: op.to_string(),
        value,
        value2,
        bg,
        color,
        scope: raw.scope.filter(|s| !s.trim().is_empty()),
        bold,
        italic,
    })
}

fn parse_scope_ranges(scope: &str) -> Option<Vec<(u32, u32, u32, u32)>> {
    let mut cleaned = scope.trim();
    if cleaned.is_empty() {
        return None;
    }
    if let Some((_sheet, rest)) = cleaned.rsplit_once('!') {
        cleaned = rest;
    }
    let mut ranges = Vec::new();
    for token in cleaned.split(|c: char| c.is_whitespace() || c == ',') {
        let token = token.trim().replace('$', "");
        if token.is_empty() {
            continue;
        }
        if let Some((a, b)) = token.split_once(':') {
            let a = a.trim();
            let b = b.trim();
            let range = if let (Some((r1, c1)), Some((r2, c2))) = (parse_a1(a), parse_a1(b)) {
                (r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2))
            } else if !a.is_empty()
                && !b.is_empty()
                && a.chars().all(|c| c.is_ascii_alphabetic())
                && b.chars().all(|c| c.is_ascii_alphabetic())
            {
                let c1 = letter_to_col_index(a)? as u32;
                let c2 = letter_to_col_index(b)? as u32;
                (0, c1.min(c2), 1_048_575, c1.max(c2))
            } else if !a.is_empty()
                && !b.is_empty()
                && a.chars().all(|c| c.is_ascii_digit())
                && b.chars().all(|c| c.is_ascii_digit())
            {
                let r1 = a.parse::<u32>().ok()?.checked_sub(1)?;
                let r2 = b.parse::<u32>().ok()?.checked_sub(1)?;
                (r1.min(r2), 0, r1.max(r2), 16_383)
            } else {
                continue;
            };
            ranges.push((
                range.0.min(1_048_575),
                range.1.min(16_383),
                range.2.min(1_048_575),
                range.3.min(16_383),
            ));
        } else if let Some((r, c)) = parse_a1(&token) {
            ranges.push((r.min(1_048_575), c.min(16_383), r.min(1_048_575), c.min(16_383)));
        } else if !token.is_empty() && token.chars().all(|c| c.is_ascii_alphabetic()) {
            let c = letter_to_col_index(&token)? as u32;
            if c <= 16_383 {
                ranges.push((0, c, 1_048_575, c));
            }
        } else if !token.is_empty() && token.chars().all(|c| c.is_ascii_digit()) {
            let r = token.parse::<u32>().ok()?.checked_sub(1)?;
            if r <= 1_048_575 {
                ranges.push((r, 0, r, 16_383));
            }
        }
    }
    if ranges.is_empty() {
        None
    } else {
        Some(ranges)
    }
}

fn scope_to_sqref(scope: Option<&str>) -> String {
    let ranges = scope
        .and_then(parse_scope_ranges)
        .filter(|r| !r.is_empty())
        .unwrap_or_else(|| vec![(0, 0, 1_048_575, 16_383)]);
    ranges
        .iter()
        .map(|(r1, c1, r2, c2)| {
            if r1 == r2 && c1 == c2 {
                format!("{}{}", col_index_to_letter(*c1 as usize), r1 + 1)
            } else {
                format!(
                    "{}{}:{}{}",
                    col_index_to_letter(*c1 as usize),
                    r1 + 1,
                    col_index_to_letter(*c2 as usize),
                    r2 + 1
                )
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}

fn attr_value(element: &BytesStart<'_>, name: &str) -> Option<String> {
    for attr in element.attributes().flatten() {
        if attr.key.local_name().as_ref() == name {
            return attr
                .normalized_value(XmlVersion::Implicit1_0)
                .ok()
                .map(|v| v.into_owned());
        }
    }
    None
}

fn attr_bool(element: &BytesStart<'_>, name: &str) -> bool {
    matches!(
        attr_value(element, name).as_deref(),
        Some("1") | Some("true") | Some("TRUE") | Some("on")
    )
}

fn attr_f64(element: &BytesStart<'_>, name: &str) -> Option<f64> {
    attr_value(element, name)?.trim().parse::<f64>().ok()
}

fn attr_u32(element: &BytesStart<'_>, name: &str) -> Option<u32> {
    attr_value(element, name)?.trim().parse::<u32>().ok()
}

fn resolve_entity(name: &str) -> &'static str {
    match name {
        "amp" => "&",
        "lt" => "<",
        "gt" => ">",
        "quot" => "\"",
        "apos" => "'",
        _ => "",
    }
}

fn zip_text<R: Read + std::io::Seek>(archive: &mut zip::ZipArchive<R>, name: &str) -> Option<String> {
    let mut file = archive.by_name(name).ok()?;
    let mut out = String::new();
    file.read_to_string(&mut out).ok()?;
    Some(out)
}

fn page_margins_to_preset(left: f64, right: f64, top: f64, bottom: f64) -> String {
    let presets = [
        ("narrow", 0.25_f64, 0.75_f64),
        ("normal", 0.7_f64, 0.75_f64),
        ("wide", 1.0_f64, 1.0_f64),
    ];
    let mut best = ("normal", f64::MAX);
    for (name, horizontal, vertical) in presets {
        let score = (left - horizontal).powi(2)
            + (right - horizontal).powi(2)
            + (top - vertical).powi(2)
            + (bottom - vertical).powi(2);
        if score < best.1 {
            best = (name, score);
        }
    }
    best.0.to_string()
}

fn page_margin_preset_values(preset: &str) -> (f64, f64, f64, f64, f64, f64) {
    match preset.trim().to_ascii_lowercase().as_str() {
        "narrow" => (0.25, 0.25, 0.75, 0.75, 0.3, 0.3),
        "wide" => (1.0, 1.0, 1.0, 1.0, 0.5, 0.5),
        _ => (0.7, 0.7, 0.75, 0.75, 0.3, 0.3),
    }
}

fn strip_sheet_prefix(text: &str) -> &str {
    text.rsplit_once('!').map(|(_, rest)| rest).unwrap_or(text)
}

fn normalize_defined_range(raw: &str) -> Option<String> {
    let cleaned = raw.trim().trim_start_matches('=');
    let token = cleaned
        .split(|c: char| c.is_whitespace() || c == ',')
        .next()?
        .trim();
    let range = strip_sheet_prefix(token).replace('$', "");
    if let Some((a, b)) = range.split_once(':') {
        let (r1, c1) = parse_a1(a.trim())?;
        let (r2, c2) = parse_a1(b.trim())?;
        return Some(format!(
            "{}{}:{}{}",
            col_index_to_letter(c1 as usize),
            r1 + 1,
            col_index_to_letter(c2 as usize),
            r2 + 1
        ));
    }
    let (r, c) = parse_a1(&range)?;
    Some(format!("{}{}", col_index_to_letter(c as usize), r + 1))
}

fn parse_print_area_range(area: &str) -> Option<(u32, u32, u32, u32)> {
    let cleaned = area.trim().trim_start_matches('=');
    let token = cleaned
        .split(|c: char| c.is_whitespace() || c == ',')
        .next()?
        .trim();
    let range = strip_sheet_prefix(token).replace('$', "");
    if let Some((a, b)) = range.split_once(':') {
        let (r1, c1) = parse_a1(a.trim())?;
        let (r2, c2) = parse_a1(b.trim())?;
        let (r1, r2) = (r1.min(r2), r1.max(r2));
        let (c1, c2) = (c1.min(c2), c1.max(c2));
        Some((
            r1.min(1_048_575),
            c1.min(16_383),
            r2.min(1_048_575),
            c2.min(16_383),
        ))
    } else {
        let (r, c) = parse_a1(&range)?;
        let r = r.min(1_048_575);
        let c = c.min(16_383);
        Some((r, c, r, c))
    }
}

fn print_titles_repeat_first_row(raw: &str) -> bool {
    for token in raw.split(|c: char| c.is_whitespace() || c == ',') {
        let token = token.trim();
        if token.is_empty() {
            continue;
        }
        let body = strip_sheet_prefix(token).replace('$', "");
        if let Some((a, b)) = body.split_once(':') {
            if let (Ok(r1), Ok(r2)) = (a.trim().parse::<u32>(), b.trim().parse::<u32>()) {
                if r1 <= 1 && r2 >= 1 {
                    return true;
                }
            }
        }
    }
    false
}

fn is_formula_ident(c: char) -> bool {
    c.is_ascii_alphanumeric() || c == '_' || c == '.'
}

fn is_formula_ref_boundary(chars: &[char], idx: usize) -> bool {
    if idx == 0 {
        return true;
    }
    let prev = chars[idx - 1];
    !is_formula_ident(prev) && prev != '$'
}

fn shift_formula_rows(
    formula: &str,
    current_sheet: &str,
    row_shifts: &HashMap<String, i32>,
) -> String {
    let chars: Vec<char> = formula.chars().collect();
    let n = chars.len();
    let mut out = String::with_capacity(formula.len() + 8);
    let current_key = current_sheet.trim().to_lowercase();
    let current_shift = if current_key.is_empty() {
        0
    } else {
        row_shifts.get(&current_key).copied().unwrap_or(0)
    };
    let mut ctx_sheet: Option<String> = None;
    let delta_for = |ctx: &Option<String>| -> i32 {
        match ctx {
            Some(name) => row_shifts
                .get(&name.trim().to_lowercase())
                .copied()
                .unwrap_or(0),
            None => current_shift,
        }
    };
    let mut i = 0usize;
    while i < n {
        let ch = chars[i];
        if ch == '"' {
            out.push(ch);
            i += 1;
            while i < n {
                let c = chars[i];
                out.push(c);
                i += 1;
                if c == '"' {
                    if i < n && chars[i] == '"' {
                        out.push('"');
                        i += 1;
                    } else {
                        break;
                    }
                }
            }
            ctx_sheet = None;
            continue;
        }
        if ch == '\'' {
            out.push(ch);
            i += 1;
            let mut name = String::new();
            while i < n {
                let c = chars[i];
                out.push(c);
                i += 1;
                if c == '\'' {
                    if i < n && chars[i] == '\'' {
                        out.push('\'');
                        name.push('\'');
                        i += 1;
                    } else {
                        break;
                    }
                } else {
                    name.push(c);
                }
            }
            if i < n && chars[i] == '!' {
                out.push('!');
                i += 1;
                ctx_sheet = Some(name);
            } else {
                ctx_sheet = None;
            }
            continue;
        }
        let could_start_cell = (ch.is_ascii_alphabetic() && is_formula_ref_boundary(&chars, i))
            || (ch == '$'
                && i + 1 < n
                && chars[i + 1].is_ascii_alphabetic()
                && is_formula_ref_boundary(&chars, i));
        if could_start_cell {
            let start = i;
            let mut j = i;
            let abs_col = if chars[j] == '$' {
                j += 1;
                true
            } else {
                false
            };
            let col_start = j;
            while j < n && chars[j].is_ascii_alphabetic() {
                j += 1;
            }
            let col_letters: String = chars[col_start..j].iter().collect();
            if !col_letters.is_empty() && col_letters.len() <= 3 {
                let col_valid = letter_to_col_index(&col_letters)
                    .map(|c| c <= 16_383)
                    .unwrap_or(false);
                if col_valid {
                    let mut k = j;
                    let abs_row = if k < n && chars[k] == '$' {
                        k += 1;
                        true
                    } else {
                        false
                    };
                    let row_start = k;
                    while k < n && chars[k].is_ascii_digit() {
                        k += 1;
                    }
                    if row_start < k {
                        let row_digits: String = chars[row_start..k].iter().collect();
                        let after_ok =
                            k >= n || (!is_formula_ident(chars[k]) && chars[k] != '$');
                        if after_ok {
                            if k < n && chars[k] == '!' && !abs_col {
                                out.extend(&chars[start..=k]);
                                ctx_sheet = Some(chars[start..k].iter().collect());
                                i = k + 1;
                                continue;
                            }
                            if !(k < n && chars[k] == '(') {
                                let delta = delta_for(&ctx_sheet);
                                let row_ok = row_digits.parse::<i64>().ok().and_then(|r| {
                                    let nr = r + delta as i64;
                                    if (1..=1_048_576).contains(&nr) {
                                        Some(nr)
                                    } else {
                                        None
                                    }
                                });
                                match row_ok {
                                    Some(nr) if delta != 0 => {
                                        if abs_col {
                                            out.push('$');
                                        }
                                        out.push_str(&col_letters);
                                        if abs_row {
                                            out.push('$');
                                        }
                                        out.push_str(&nr.to_string());
                                    }
                                    _ => out.extend(&chars[start..k]),
                                }
                                if !(k < n && chars[k] == ':') {
                                    ctx_sheet = None;
                                }
                                i = k;
                                continue;
                            }
                        }
                    }
                }
            }
        }
        if (ch.is_ascii_digit()
            || (ch == '$' && i + 1 < n && chars[i + 1].is_ascii_digit()))
            && is_formula_ref_boundary(&chars, i)
        {
            let start = i;
            let mut j = i;
            let abs_a = if chars[j] == '$' {
                j += 1;
                true
            } else {
                false
            };
            let a_start = j;
            while j < n && chars[j].is_ascii_digit() {
                j += 1;
            }
            if a_start < j && j < n && chars[j] == ':' {
                let a_digits: String = chars[a_start..j].iter().collect();
                j += 1;
                let abs_b = if j < n && chars[j] == '$' {
                    j += 1;
                    true
                } else {
                    false
                };
                let b_start = j;
                while j < n && chars[j].is_ascii_digit() {
                    j += 1;
                }
                if b_start < j {
                    let b_digits: String = chars[b_start..j].iter().collect();
                    let after_ok = j >= n || !is_formula_ident(chars[j]);
                    if after_ok {
                        let delta = delta_for(&ctx_sheet);
                        if let (Ok(ra), Ok(rb)) =
                            (a_digits.parse::<i64>(), b_digits.parse::<i64>())
                        {
                            let na = ra + delta as i64;
                            let nb = rb + delta as i64;
                            if delta != 0
                                && (1..=1_048_576).contains(&na)
                                && (1..=1_048_576).contains(&nb)
                            {
                                if abs_a {
                                    out.push('$');
                                }
                                out.push_str(&na.to_string());
                                out.push(':');
                                if abs_b {
                                    out.push('$');
                                }
                                out.push_str(&nb.to_string());
                            } else {
                                out.extend(&chars[start..j]);
                            }
                            ctx_sheet = None;
                            i = j;
                            continue;
                        }
                    }
                }
            }
        }
        if ch.is_ascii_alphabetic() || ch == '_' {
            let start = i;
            let mut j = i;
            while j < n && is_formula_ident(chars[j]) {
                j += 1;
            }
            if j < n && chars[j] == '!' {
                let name: String = chars[start..j].iter().collect();
                out.extend(&chars[start..=j]);
                ctx_sheet = Some(name);
                i = j + 1;
                continue;
            }
            out.extend(&chars[start..j]);
            ctx_sheet = None;
            i = j;
            continue;
        }
        out.push(ch);
        if ch != ':' {
            ctx_sheet = None;
        }
        i += 1;
    }
    out
}

fn join_zip_path(base_dir: &str, target: &str) -> String {
    let mut parts: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        base_dir.split('/').filter(|s| !s.is_empty()).collect()
    };
    for seg in target.trim_start_matches('/').split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            s => parts.push(s),
        }
    }
    parts.join("/")
}

fn rels_path_for(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

fn zip_bytes<R: Read + std::io::Seek>(
    archive: &mut zip::ZipArchive<R>,
    name: &str,
) -> Option<Vec<u8>> {
    let mut file = archive.by_name(name).ok()?;
    let mut out = Vec::new();
    file.read_to_end(&mut out).ok()?;
    Some(out)
}

fn read_relationships<R: Read + std::io::Seek>(
    archive: &mut zip::ZipArchive<R>,
    part: &str,
) -> HashMap<String, (String, String)> {
    let mut out = HashMap::new();
    let Some(rels_xml) = zip_text(archive, &rels_path_for(part)) else {
        return out;
    };
    let mut reader = quick_xml::Reader::from_str(&rels_xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                if e.local_name().as_ref() == "Relationship" {
                    if let (Some(id), Some(typ), Some(target)) = (
                        attr_value(&e, "Id"),
                        attr_value(&e, "Type"),
                        attr_value(&e, "Target"),
                    ) {
                        out.insert(id, (typ, target));
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    out
}

fn base64_encode(data: &[u8]) -> String {
    const TABLE: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity(data.len().div_ceil(3) * 4);
    for chunk in data.chunks(3) {
        let b0 = chunk[0];
        let b1 = chunk.get(1).copied().unwrap_or(0);
        let b2 = chunk.get(2).copied().unwrap_or(0);
        out.push(TABLE[(b0 >> 2) as usize] as char);
        out.push(TABLE[(((b0 & 0x03) << 4) | (b1 >> 4)) as usize] as char);
        if chunk.len() > 1 {
            out.push(TABLE[(((b1 & 0x0f) << 2) | (b2 >> 6)) as usize] as char);
        } else {
            out.push('=');
        }
        if chunk.len() > 2 {
            out.push(TABLE[(b2 & 0x3f) as usize] as char);
        } else {
            out.push('=');
        }
    }
    out
}

fn decode_general_ref(raw: &str) -> String {
    raw.strip_prefix('#')
        .and_then(|n| n.strip_suffix(';'))
        .and_then(|n| n.parse::<u32>().ok())
        .and_then(char::from_u32)
        .map(|c| c.to_string())
        .unwrap_or_else(|| resolve_entity(raw).to_string())
}

fn chart_color_from_value(kind: &str, raw: &str) -> Option<String> {
    let value = raw.trim();
    if kind == "srgbClr" {
        let hex = value.trim_start_matches('#');
        if hex.len() == 6 && hex.chars().all(|c| c.is_ascii_hexdigit()) {
            return Some(format!("#{}", hex.to_ascii_lowercase()));
        }
        return None;
    }
    let base = match value {
        "dk1" | "tx1" => "#000000",
        "lt1" | "bg1" => "#ffffff",
        "dk2" | "tx2" => "#44546a",
        "lt2" | "bg2" => "#e7e6e6",
        "accent1" => "#4472c4",
        "accent2" => "#ed7d31",
        "accent3" => "#a5a5a5",
        "accent4" => "#ffc000",
        "accent5" => "#5b9bd5",
        "accent6" => "#70ad47",
        "hlink" => "#0563c1",
        "folHlink" => "#954f72",
        _ => return None,
    };
    Some(base.to_string())
}

#[derive(Clone, Copy, PartialEq)]
enum ChartField {
    None,
    Title,
    SeriesName,
    Category,
    Value,
    XValue,
}

#[derive(Default)]
struct RawChartSeries {
    name: String,
    categories: Vec<String>,
    values: Vec<Option<f64>>,
    x_values: Vec<Option<f64>>,
    color: String,
    category_ref: String,
    value_ref: String,
    x_ref: String,
}

fn ensure_string_len(vec: &mut Vec<String>, len: usize) {
    if vec.len() < len {
        vec.resize_with(len, String::new);
    }
}

fn ensure_number_len(vec: &mut Vec<Option<f64>>, len: usize) {
    if vec.len() < len {
        vec.resize_with(len, || None);
    }
}

fn set_chart_field_text(
    field: ChartField,
    idx: usize,
    text: &str,
    title: &mut String,
    current: &mut RawChartSeries,
) {
    match field {
        ChartField::Title => {
            if idx == 0 || title.is_empty() {
                *title = text.trim().to_string();
            }
        }
        ChartField::SeriesName => {
            if idx == 0 || current.name.is_empty() {
                current.name = text.trim().to_string();
            }
        }
        ChartField::Category => {
            ensure_string_len(&mut current.categories, idx + 1);
            current.categories[idx] = text.trim().to_string();
        }
        _ => {}
    }
}

fn set_chart_field_number(
    field: ChartField,
    idx: usize,
    value: Option<f64>,
    current: &mut RawChartSeries,
) {
    match field {
        ChartField::Value => {
            ensure_number_len(&mut current.values, idx + 1);
            current.values[idx] = value;
        }
        ChartField::XValue => {
            ensure_number_len(&mut current.x_values, idx + 1);
            current.x_values[idx] = value;
        }
        ChartField::Category => {
            ensure_string_len(&mut current.categories, idx + 1);
            if let Some(v) = value {
                current.categories[idx] = if v.fract() == 0.0 {
                    format!("{}", v as i64)
                } else {
                    v.to_string()
                };
            }
        }
        ChartField::Title => {}
        ChartField::SeriesName => {}
        ChartField::None => {}
    }
}

fn parse_chart_xml(xml: &str) -> Option<EmbeddedChart> {
    let mut chart = EmbeddedChart::default();
    let mut chart_type_tag = String::new();
    let mut chart_type_seen = false;
    let mut in_chart_type = false;
    let mut in_plot_area = false;
    let mut in_title = false;
    let mut in_title_tx = false;
    let mut title_text = String::new();
    let mut in_series = false;
    let mut in_tx = false;
    let mut in_cat = false;
    let mut in_val = false;
    let mut in_xval = false;
    let mut in_ser_sppr = false;
    let mut in_dpt = false;
    let mut cache_field = ChartField::None;
    let mut cache_is_string = false;
    let mut point_idx: Option<usize> = None;
    let mut point_text = String::new();
    let mut in_point_v = false;
    let mut in_pt = false;
    let mut in_f = false;
    let mut f_text = String::new();
    let mut f_field = ChartField::None;
    let mut cache_count: Option<usize> = None;
    let mut current = RawChartSeries::default();
    let mut rich_title = false;

    let current_field = |in_title: bool,
                         in_series: bool,
                         in_tx: bool,
                         in_cat: bool,
                         in_val: bool,
                         in_xval: bool|
     -> ChartField {
        if in_title {
            ChartField::Title
        } else if in_series {
            if in_tx {
                ChartField::SeriesName
            } else if in_cat {
                ChartField::Category
            } else if in_val {
                ChartField::Value
            } else if in_xval {
                ChartField::XValue
            } else {
                ChartField::None
            }
        } else {
            ChartField::None
        }
    };

    let mut reader = quick_xml::Reader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "barChart" | "bar3DChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "column".to_string();
                        }
                    }
                    "lineChart" | "line3DChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "line".to_string();
                        }
                    }
                    "areaChart" | "area3DChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "area".to_string();
                        }
                    }
                    "pieChart" | "pie3DChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "pie".to_string();
                        }
                    }
                    "doughnutChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "doughnut".to_string();
                        }
                    }
                    "scatterChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "scatter".to_string();
                        }
                    }
                    "radarChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "line".to_string();
                        }
                    }
                    "bubbleChart" => {
                        if !chart_type_seen {
                            chart_type_seen = true;
                            in_chart_type = true;
                            chart_type_tag = local.as_ref().to_string();
                            chart.chart_type = "scatter".to_string();
                        }
                    }
                    "barDir" if in_chart_type => {
                        if attr_value(&e, "val").as_deref() == Some("bar") {
                            chart.chart_type = "bar".to_string();
                        }
                    }
                    "grouping" if in_chart_type => {
                        if let Some(val) = attr_value(&e, "val") {
                            chart.grouping = val;
                        }
                    }
                    "scatterStyle" if in_chart_type => {
                        if let Some(val) = attr_value(&e, "val") {
                            if chart.grouping.is_empty() {
                                chart.grouping = val;
                            }
                        }
                    }
                    "plotArea" => in_plot_area = true,
                    "title" if !in_plot_area && !in_series => {
                        in_title = true;
                        title_text.clear();
                        rich_title = false;
                    }
                    "tx" if in_title && !in_series => in_title_tx = true,
                    "tx" if in_series => in_tx = true,
                    "ser" if in_chart_type => {
                        in_series = true;
                        current = RawChartSeries::default();
                    }
                    "cat" if in_series => in_cat = true,
                    "val" if in_series => in_val = true,
                    "yVal" if in_series => in_val = true,
                    "xVal" if in_series => in_xval = true,
                    "strCache" | "strLit" | "numCache" | "numLit" => {
                        let field = current_field(
                            in_title,
                            in_series,
                            in_tx,
                            in_cat,
                            in_val,
                            in_xval,
                        );
                        if field != ChartField::None {
                            cache_field = field;
                            cache_is_string = local.as_ref().starts_with("str");
                            cache_count = None;
                        }
                    }
                    "ptCount" if cache_field != ChartField::None => {
                        cache_count = attr_u32(&e, "val").map(|v| v as usize);
                    }
                    "pt" if cache_field != ChartField::None => {
                        in_pt = true;
                        point_idx = attr_u32(&e, "idx").map(|v| v as usize);
                        point_text.clear();
                    }
                    "v" if point_idx.is_some() && cache_field != ChartField::None => {
                        in_point_v = true;
                        point_text.clear();
                    }
                    "v" if in_series && in_tx && !in_title => {
                        point_idx = Some(0);
                        in_point_v = true;
                        point_text.clear();
                        cache_field = ChartField::SeriesName;
                        cache_is_string = true;
                    }
                    "f" => {
                        let field = if in_series {
                            current_field(
                                in_title,
                                in_series,
                                in_tx,
                                in_cat,
                                in_val,
                                in_xval,
                            )
                        } else if in_title {
                            ChartField::Title
                        } else {
                            ChartField::None
                        };
                        if field != ChartField::None {
                            in_f = true;
                            f_text.clear();
                            f_field = field;
                        }
                    }
                    "spPr" if in_series && !in_dpt => in_ser_sppr = true,
                    "dPt" if in_series => in_dpt = true,
                    "srgbClr" | "schemeClr" if in_ser_sppr && !in_dpt => {
                        if current.color.is_empty() {
                            if let Some(val) = attr_value(&e, "val") {
                                if let Some(hex) = chart_color_from_value(local.as_ref(), &val) {
                                    current.color = hex;
                                }
                            }
                        }
                    }
                    "t" if in_title && !in_plot_area => {
                        rich_title = true;
                    }
                    "legend" if !in_series => chart.legend = true,
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "barDir" if in_chart_type => {
                        if attr_value(&e, "val").as_deref() == Some("bar") {
                            chart.chart_type = "bar".to_string();
                        }
                    }
                    "grouping" if in_chart_type => {
                        if let Some(val) = attr_value(&e, "val") {
                            chart.grouping = val;
                        }
                    }
                    "scatterStyle" if in_chart_type => {
                        if let Some(val) = attr_value(&e, "val") {
                            if chart.grouping.is_empty() {
                                chart.grouping = val;
                            }
                        }
                    }
                    "ptCount" if cache_field != ChartField::None => {
                        cache_count = attr_u32(&e, "val").map(|v| v as usize);
                    }
                    "pt" if cache_field != ChartField::None => {
                        if let Some(idx) = attr_u32(&e, "idx").map(|v| v as usize) {
                            let field = cache_field;
                            if cache_is_string {
                                set_chart_field_text(
                                    field,
                                    idx,
                                    "",
                                    &mut title_text,
                                    &mut current,
                                );
                            } else {
                                set_chart_field_number(field, idx, None, &mut current);
                            }
                        }
                    }
                    "v" if in_series && in_tx && !in_title => {
                        if let Some(text) = attr_value(&e, "val") {
                            set_chart_field_text(
                                ChartField::SeriesName,
                                0,
                                &text,
                                &mut title_text,
                                &mut current,
                            );
                        }
                    }
                    "srgbClr" | "schemeClr" if in_ser_sppr && !in_dpt => {
                        if current.color.is_empty() {
                            if let Some(val) = attr_value(&e, "val") {
                                if let Some(hex) = chart_color_from_value(local.as_ref(), &val) {
                                    current.color = hex;
                                }
                            }
                        }
                    }
                    "legend" if !in_series => chart.legend = true,
                    "title" if !in_plot_area && !in_series && chart.title.is_empty() => {}
                    _ => {}
                }
            }
            Ok(Event::Text(e)) => {
                if in_point_v {
                    point_text.push_str(&e.xml_content(XmlVersion::Implicit1_0));
                } else if in_f {
                    f_text.push_str(&e.xml_content(XmlVersion::Implicit1_0));
                } else if rich_title {
                    title_text.push_str(&e.xml_content(XmlVersion::Implicit1_0));
                }
            }
            Ok(Event::GeneralRef(e)) => {
                let raw = e.xml_content(XmlVersion::Implicit1_0);
                let resolved = decode_general_ref(&raw);
                if in_point_v {
                    point_text.push_str(&resolved);
                } else if in_f {
                    f_text.push_str(&resolved);
                } else if rich_title {
                    title_text.push_str(&resolved);
                }
            }
            Ok(Event::End(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "pt" if cache_field != ChartField::None => {
                        if let Some(idx) = point_idx.take() {
                            let field = cache_field;
                            if cache_is_string {
                                set_chart_field_text(
                                    field,
                                    idx,
                                    &point_text,
                                    &mut title_text,
                                    &mut current,
                                );
                            } else {
                                let num = point_text.trim().parse::<f64>().ok();
                                set_chart_field_number(field, idx, num, &mut current);
                            }
                        }
                        in_point_v = false;
                        in_pt = false;
                        point_text.clear();
                    }
                    "v" if in_point_v => {
                        if !in_pt && cache_field != ChartField::None {
                            if let Some(idx) = point_idx.take() {
                                let field = cache_field;
                                if cache_is_string {
                                    set_chart_field_text(
                                        field,
                                        idx,
                                        &point_text,
                                        &mut title_text,
                                        &mut current,
                                    );
                                } else {
                                    let num = point_text.trim().parse::<f64>().ok();
                                    set_chart_field_number(field, idx, num, &mut current);
                                }
                            }
                            cache_field = ChartField::None;
                        }
                        in_point_v = false;
                        if !in_pt {
                            point_text.clear();
                            point_idx = None;
                        }
                    }
                    "strCache" | "strLit" | "numCache" | "numLit"
                        if cache_field != ChartField::None =>
                    {
                        if let Some(count) = cache_count.take() {
                            match cache_field {
                                ChartField::Category => {
                                    ensure_string_len(&mut current.categories, count);
                                }
                                ChartField::Value => {
                                    ensure_number_len(&mut current.values, count);
                                }
                                ChartField::XValue => {
                                    ensure_number_len(&mut current.x_values, count);
                                }
                                _ => {}
                            }
                        }
                        cache_field = ChartField::None;
                        point_idx = None;
                        in_point_v = false;
                        in_pt = false;
                    }
                    "f" if in_f => {
                        in_f = false;
                        let reference = f_text.trim().to_string();
                        if in_series {
                            match f_field {
                                ChartField::Category => current.category_ref = reference,
                                ChartField::Value => current.value_ref = reference,
                                ChartField::XValue => current.x_ref = reference,
                                _ => {}
                            }
                        }
                        f_field = ChartField::None;
                        f_text.clear();
                    }
                    "spPr" if in_ser_sppr => in_ser_sppr = false,
                    "dPt" if in_dpt => in_dpt = false,
                    "cat" if in_series => in_cat = false,
                    "val" if in_series => in_val = false,
                    "yVal" if in_series => in_val = false,
                    "xVal" if in_series => in_xval = false,
                    "tx" if in_series => in_tx = false,
                    "tx" if in_title_tx => in_title_tx = false,
                    "ser" if in_series => {
                        in_series = false;
                        in_tx = false;
                        in_cat = false;
                        in_val = false;
                        in_xval = false;
                        in_ser_sppr = false;
                        in_dpt = false;
                        cache_field = ChartField::None;
                        point_idx = None;
                        in_point_v = false;
                        in_f = false;
                        chart.series.push(ChartSeriesData {
                            name: current.name.trim().to_string(),
                            categories: std::mem::take(&mut current.categories),
                            values: std::mem::take(&mut current.values),
                            x_values: std::mem::take(&mut current.x_values),
                            color: std::mem::take(&mut current.color),
                            category_ref: std::mem::take(&mut current.category_ref),
                            value_ref: std::mem::take(&mut current.value_ref),
                            x_ref: std::mem::take(&mut current.x_ref),
                        });
                        current = RawChartSeries::default();
                    }
                    "title" if in_title => {
                        in_title = false;
                        rich_title = false;
                        chart.title = title_text.trim().to_string();
                    }
                    "plotArea" => in_plot_area = false,
                    name if in_chart_type && name == chart_type_tag => {
                        in_chart_type = false;
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    if chart.chart_type.is_empty() {
        return None;
    }
    Some(chart)
}

fn parse_drawing_visuals(
    zip: &mut zip::ZipArchive<File>,
    drawing_part: &str,
) -> (Vec<EmbeddedChart>, Vec<EmbeddedImage>) {
    let mut charts = Vec::new();
    let mut images = Vec::new();
    let Some(xml) = zip_text(zip, drawing_part) else {
        return (charts, images);
    };
    let rels = read_relationships(zip, drawing_part);
    let base_dir = drawing_part.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
    let mut active = false;
    let mut anchor_name = String::new();
    let mut from_col = 0u32;
    let mut from_row = 0u32;
    let mut to_col = 0u32;
    let mut to_row = 0u32;
    let mut section = 0u8;
    let mut in_coord = 0u8;
    let mut coord_text = String::new();
    let mut pending_chart_rid: Option<String> = None;
    let mut pending_image_rid: Option<String> = None;

    let mut reader = quick_xml::Reader::from_str(&xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor" => {
                        active = true;
                        anchor_name.clear();
                        from_col = 0;
                        from_row = 0;
                        to_col = 0;
                        to_row = 0;
                        section = 0;
                        in_coord = 0;
                        pending_chart_rid = None;
                        pending_image_rid = None;
                    }
                    "from" if active => section = 1,
                    "to" if active => section = 2,
                    "col" if active && section != 0 => {
                        in_coord = 1;
                        coord_text.clear();
                    }
                    "row" if active && section != 0 => {
                        in_coord = 2;
                        coord_text.clear();
                    }
                    "cNvPr" if active && anchor_name.is_empty() => {
                        if let Some(name) = attr_value(&e, "name") {
                            anchor_name = name;
                        }
                    }
                    "chart" if active && pending_chart_rid.is_none() => {
                        if let Some(rid) = attr_value(&e, "id") {
                            pending_chart_rid = Some(rid);
                        }
                    }
                    "blip" if active && pending_image_rid.is_none() => {
                        if let Some(rid) = attr_value(&e, "embed") {
                            pending_image_rid = Some(rid);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "cNvPr" if active && anchor_name.is_empty() => {
                        if let Some(name) = attr_value(&e, "name") {
                            anchor_name = name;
                        }
                    }
                    "chart" if active && pending_chart_rid.is_none() => {
                        if let Some(rid) = attr_value(&e, "id") {
                            pending_chart_rid = Some(rid);
                        }
                    }
                    "blip" if active && pending_image_rid.is_none() => {
                        if let Some(rid) = attr_value(&e, "embed") {
                            pending_image_rid = Some(rid);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(e)) => {
                if in_coord != 0 {
                    coord_text.push_str(&e.xml_content(XmlVersion::Implicit1_0));
                }
            }
            Ok(Event::GeneralRef(e)) => {
                if in_coord != 0 {
                    let raw = e.xml_content(XmlVersion::Implicit1_0);
                    coord_text.push_str(&decode_general_ref(&raw));
                }
            }
            Ok(Event::End(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "col" | "row" if in_coord != 0 => {
                        let value = coord_text.trim().parse::<u32>().unwrap_or(0);
                        if in_coord == 1 {
                            if section == 1 {
                                from_col = value;
                            } else if section == 2 {
                                to_col = value;
                            }
                        } else if in_coord == 2 {
                            if section == 1 {
                                from_row = value;
                            } else if section == 2 {
                                to_row = value;
                            }
                        }
                        in_coord = 0;
                        coord_text.clear();
                    }
                    "from" | "to" if active => section = 0,
                    "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor" if active => {
                        if let Some(rid) = pending_chart_rid.take() {
                            if let Some((_, target)) = rels.get(&rid) {
                                if !target.starts_with("http") {
                                    let part = join_zip_path(base_dir, target);
                                    if let Some(chart_xml) = zip_text(zip, &part) {
                                        if let Some(mut chart) = parse_chart_xml(&chart_xml) {
                                            chart.name = if anchor_name.is_empty() {
                                                "Chart".to_string()
                                            } else {
                                                anchor_name.clone()
                                            };
                                            chart.from_col = from_col;
                                            chart.from_row = from_row;
                                            chart.to_col = to_col;
                                            chart.to_row = to_row;
                                            charts.push(chart);
                                        }
                                    }
                                }
                            }
                        }
                        if let Some(rid) = pending_image_rid.take() {
                            if let Some((_, target)) = rels.get(&rid) {
                                if !target.starts_with("http") {
                                    let part = join_zip_path(base_dir, target);
                                    let lower = part.to_lowercase();
                                    let mime = if lower.ends_with(".png") {
                                        Some("image/png")
                                    } else if lower.ends_with(".jpg") || lower.ends_with(".jpeg") {
                                        Some("image/jpeg")
                                    } else if lower.ends_with(".gif") {
                                        Some("image/gif")
                                    } else if lower.ends_with(".bmp") {
                                        Some("image/bmp")
                                    } else if lower.ends_with(".webp") {
                                        Some("image/webp")
                                    } else if lower.ends_with(".svg") {
                                        Some("image/svg+xml")
                                    } else {
                                        None
                                    };
                                    if let Some(mime) = mime {
                                        if let Some(bytes) = zip_bytes(zip, &part) {
                                            if !bytes.is_empty() && bytes.len() <= 12 * 1024 * 1024 {
                                                images.push(EmbeddedImage {
                                                    name: if anchor_name.is_empty() {
                                                        "Image".to_string()
                                                    } else {
                                                        anchor_name.clone()
                                                    },
                                                    mime: mime.to_string(),
                                                    data_url: format!(
                                                        "data:{};base64,{}",
                                                        mime,
                                                        base64_encode(&bytes)
                                                    ),
                                                    from_col,
                                                    from_row,
                                                    to_col,
                                                    to_row,
                                                });
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        active = false;
                        anchor_name.clear();
                        section = 0;
                        in_coord = 0;
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    (charts, images)
}

fn apply_sheet_xml_attrs(extras: &mut SheetExtras, e: &BytesStart<'_>) {
    match e.local_name().as_ref() {
        "col" => {
            let mut min = 1u32;
            let mut max = 1u32;
            let mut width: Option<f64> = None;
            let mut custom = false;
            let mut hidden = false;
            for attr in e.attributes().flatten() {
                match attr.key.local_name().as_ref() {
                    "min" => min = attr_u32_raw(&attr.value).unwrap_or(1),
                     "max" => max = attr_u32_raw(&attr.value).unwrap_or(min),
                     "width" => width = attr_f64_raw(&attr.value),
                     "customWidth" => custom = attr_bool_raw(&attr.value),
                     "hidden" => hidden = attr_bool_raw(&attr.value),
                    _ => {}
                }
            }
            if min >= 1 && max >= min {
                let capped_max = max.min(min.saturating_add(512));
                for col in min..=capped_max {
                    let idx = col - 1;
                    if hidden {
                        extras.hidden_cols.push(idx);
                    }
                    if custom || hidden {
                        extras.explicit_col_widths.push(idx);
                    }
                    if let Some(w) = width {
                        if w > 0.0 {
                            extras.col_widths.insert(idx, (w * 7.0).round());
                        }
                    }
                }
            }
        }
        "row" => {
            let mut r: Option<u32> = None;
            let mut hidden = false;
            let mut ht: Option<f64> = None;
            for attr in e.attributes().flatten() {
                match attr.key.local_name().as_ref() {
                    "r" => r = attr_u32_raw(&attr.value),
                     "hidden" => hidden = attr_bool_raw(&attr.value),
                     "ht" => ht = attr_f64_raw(&attr.value),
                    _ => {}
                }
            }
            if let Some(r) = r {
                if r >= 1 {
                    let idx = r - 1;
                    if hidden {
                        extras.hidden_rows.push(idx);
                    }
                    if let Some(ht) = ht {
                        if ht > 0.0 {
                            extras
                                .row_heights
                                .insert(idx, (ht * 4.0 / 3.0).round());
                        }
                    }
                }
            }
        }
        "pane" => {
            let state = attr_value(e, "state").unwrap_or_default();
            if state == "frozen" || state == "frozenSplit" {
                if let Some(x) = attr_f64(e, "xSplit") {
                    extras.freeze_cols = x.max(0.0).round().min(16_383.0) as u32;
                }
                if let Some(y) = attr_f64(e, "ySplit") {
                    extras.freeze_rows = y.max(0.0).round().min(1_048_575.0) as u32;
                }
            }
        }
        "sheetProtection" => {
            let sheet_attr = attr_value(e, "sheet");
            if !matches!(sheet_attr.as_deref(), Some("0") | Some("false")) {
                extras.protected = true;
            }
        }
        "pageMargins" => {
            let left = attr_f64(e, "left").unwrap_or(0.7);
            let right = attr_f64(e, "right").unwrap_or(0.7);
            let top = attr_f64(e, "top").unwrap_or(0.75);
            let bottom = attr_f64(e, "bottom").unwrap_or(0.75);
            extras.page_setup.margins = page_margins_to_preset(left, right, top, bottom);
        }
        "pageSetup" => {
            if let Some(orientation) = attr_value(e, "orientation") {
                extras.page_setup.orientation = if orientation.eq_ignore_ascii_case("landscape") {
                    "landscape".to_string()
                } else {
                    "portrait".to_string()
                };
            }
            if let Some(paper) = attr_u32(e, "paperSize") {
                extras.page_setup.paper = if paper == 1 {
                    "Letter".to_string()
                } else {
                    "A4".to_string()
                };
            }
            if let Some(scale) = attr_u32(e, "scale") {
                if (10..=400).contains(&scale) {
                    extras.page_setup.scale = scale;
                }
            }
        }
        "printOptions" => {
            extras.page_setup.print_gridlines = attr_bool(e, "gridLines");
            extras.page_setup.print_headings = attr_bool(e, "headings");
        }
        _ => {}
    }
}

fn collect_cell_style(e: &BytesStart<'_>, out: &mut Vec<(u32, u32, usize)>) {
    let mut style_id: Option<usize> = None;
    let mut pos: Option<(u32, u32)> = None;
    for attr in e.attributes().flatten() {
        match attr.key.local_name().as_ref() {
            "s" => {
                style_id = attr.value.trim().parse::<usize>().ok();
            }
            "r" => {
                pos = parse_a1_bytes(attr.value.as_bytes());
            }
            _ => {}
        }
    }
    if let (Some(sid), Some((r, c))) = (style_id, pos) {
        if sid != 0 {
            out.push((r, c, sid));
        }
    }
}

fn collect_merge_cell(e: &BytesStart<'_>, out: &mut Vec<MergeRange>) {
    let Some(reference) = attr_value(e, "ref") else {
        return;
    };
    let Some((a, b)) = reference.split_once(':') else {
        return;
    };
    let (Some((r1, c1)), Some((r2, c2))) = (parse_a1(a), parse_a1(b)) else {
        return;
    };
    let (r1, r2) = (r1.min(r2), r1.max(r2));
    let (c1, c2) = (c1.min(c2), c1.max(c2));
    if r2 > r1 || c2 > c1 {
        out.push(MergeRange { r1, c1, r2, c2 });
    }
}

fn read_xlsx_sheet_extras(
    zip: &mut zip::ZipArchive<File>,
    sheet_part: &str,
    dxfs: &[DxfStyle],
) -> SheetExtras {
    let mut extras = SheetExtras::default();
    {
    let Ok(sheet_file) = zip.by_name(sheet_part) else {
        return extras;
    };
    let mut capture: u8 = 0;
    let mut in_sheet_data = false;
    let mut dv_current: Option<RawDv> = None;
    let mut dv_formula_idx: Option<u8> = None;
    let mut dv_text = String::new();
    let mut cf_scope: Option<String> = None;
    let mut cf_current: Option<RawCf> = None;
    let mut cf_in_formula = false;
    let mut cf_formula_text = String::new();
    let mut cf_counter = 0usize;
    let mut xml = quick_xml::Reader::from_reader(BufReader::new(sheet_file));
    let mut xml_buf: Vec<u8> = Vec::with_capacity(8192);
    loop {
        xml_buf.clear();
        match xml.read_event_into(&mut xml_buf) {
            Ok(Event::Start(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "col" | "row" | "pane" | "sheetProtection" | "pageMargins"
                    |  "pageSetup" | "printOptions" => apply_sheet_xml_attrs(&mut extras, &e),
                     "sheetData" => in_sheet_data = true,
                     "c" if in_sheet_data => collect_cell_style(&e, &mut extras.style_cells),
                     "mergeCell" => collect_merge_cell(&e, &mut extras.merges),
                     "dataValidation" => {
                        dv_current = Some(RawDv {
                            sqref: attr_value(&e, "sqref").unwrap_or_default(),
                            kind: attr_value(&e, "type").unwrap_or_default(),
                            operator: attr_value(&e, "operator"),
                            allow_blank: attr_bool(&e, "allowBlank"),
                            message: attr_value(&e, "error").filter(|m| !m.is_empty()),
                            formula1: None,
                            formula2: None,
                        });
                        dv_formula_idx = None;
                        dv_text.clear();
                    }
                     "formula1" if dv_current.is_some() => {
                        dv_formula_idx = Some(1);
                        dv_text.clear();
                    }
                     "formula2" if dv_current.is_some() => {
                        dv_formula_idx = Some(2);
                        dv_text.clear();
                    }
                     "oddHeader" => {
                        extras.page_setup.header.clear();
                        capture = 1;
                    }
                     "oddFooter" => {
                        extras.page_setup.footer.clear();
                        capture = 2;
                    }
                     "conditionalFormatting" => {
                        cf_scope = attr_value(&e, "sqref").and_then(|s| sqref_to_scope(&s));
                    }
                     "cfRule" => {
                        cf_current = Some(RawCf {
                            cf_type: attr_value(&e, "type").unwrap_or_default(),
                            operator: attr_value(&e, "operator"),
                            dxf_id: attr_value(&e, "dxfId")
                                .and_then(|v| v.trim().parse::<usize>().ok()),
                            text: attr_value(&e, "text"),
                            scope: cf_scope.clone(),
                            formulas: Vec::new(),
                        });
                    }
                     "formula" if cf_current.is_some() => {
                        cf_in_formula = true;
                        cf_formula_text.clear();
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => {
                let local = e.local_name();
                match local.as_ref() {
                    "col" | "row" | "pane" | "sheetProtection" | "pageMargins"
                    |  "pageSetup" | "printOptions" => apply_sheet_xml_attrs(&mut extras, &e),
                     "c" if in_sheet_data => collect_cell_style(&e, &mut extras.style_cells),
                     "mergeCell" => collect_merge_cell(&e, &mut extras.merges),
                     "dataValidation" => {
                        let raw = RawDv {
                            sqref: attr_value(&e, "sqref").unwrap_or_default(),
                            kind: attr_value(&e, "type").unwrap_or_default(),
                            operator: attr_value(&e, "operator"),
                            allow_blank: attr_bool(&e, "allowBlank"),
                            message: attr_value(&e, "error").filter(|m| !m.is_empty()),
                            formula1: None,
                            formula2: None,
                        };
                        finalize_raw_dv(raw, &mut extras.validations);
                    }
                     "formula1" if dv_current.is_some() => {
                        if let Some(cur) = dv_current.as_mut() {
                            cur.formula1 = Some(String::new());
                        }
                    }
                     "formula2" if dv_current.is_some() => {
                        if let Some(cur) = dv_current.as_mut() {
                            cur.formula2 = Some(String::new());
                        }
                    }
                     "formula" if cf_current.is_some() => {
                        if let Some(cur) = cf_current.as_mut() {
                            cur.formulas.push(String::new());
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(e)) => {
                if capture == 1 || capture == 2 || dv_formula_idx.is_some() || cf_in_formula {
                    let text = e.xml_content(XmlVersion::Implicit1_0);
                    if capture == 1 {
                        extras.page_setup.header.push_str(&text);
                    } else if capture == 2 {
                        extras.page_setup.footer.push_str(&text);
                    } else if dv_formula_idx.is_some() {
                        dv_text.push_str(&text);
                    } else if cf_in_formula {
                        cf_formula_text.push_str(&text);
                    }
                }
            }
            Ok(Event::GeneralRef(e)) => {
                if capture == 1 || capture == 2 || dv_formula_idx.is_some() || cf_in_formula {
                    let raw = e.xml_content(XmlVersion::Implicit1_0);
                    let resolved = raw
                        .strip_prefix('#')
                        .and_then(|n| n.strip_suffix(';'))
                        .and_then(|n| n.parse::<u32>().ok())
                        .and_then(char::from_u32)
                        .map(|c| c.to_string())
                        .unwrap_or_else(|| resolve_entity(&raw).to_string());
                    if capture == 1 {
                        extras.page_setup.header.push_str(&resolved);
                    } else if capture == 2 {
                        extras.page_setup.footer.push_str(&resolved);
                    } else if dv_formula_idx.is_some() {
                        dv_text.push_str(&resolved);
                    } else if cf_in_formula {
                        cf_formula_text.push_str(&resolved);
                    }
                }
            }
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                 "sheetData" => in_sheet_data = false,
                "oddHeader" | "oddFooter" => capture = 0,
                 "formula1" => {
                    if dv_formula_idx == Some(1) {
                        if let Some(cur) = dv_current.as_mut() {
                            cur.formula1 = Some(dv_text.trim().to_string());
                        }
                    }
                    dv_formula_idx = None;
                    dv_text.clear();
                }
                 "formula2" => {
                    if dv_formula_idx == Some(2) {
                        if let Some(cur) = dv_current.as_mut() {
                            cur.formula2 = Some(dv_text.trim().to_string());
                        }
                    }
                    dv_formula_idx = None;
                    dv_text.clear();
                }
                 "dataValidation" => {
                    if let Some(raw) = dv_current.take() {
                        finalize_raw_dv(raw, &mut extras.validations);
                    }
                    dv_formula_idx = None;
                    dv_text.clear();
                }
                 "formula" => {
                    if cf_in_formula {
                        cf_in_formula = false;
                        if let Some(cur) = cf_current.as_mut() {
                            cur.formulas.push(cf_formula_text.trim().to_string());
                        }
                        cf_formula_text.clear();
                    }
                }
                 "cfRule" => {
                    if let Some(raw) = cf_current.take() {
                        if let Some(rule) = convert_raw_cf(raw, dxfs, &mut cf_counter) {
                            extras.cf_rules.push(rule);
                        }
                    }
                }
                "conditionalFormatting" => cf_scope = None,
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    }
    extras.merges.sort_by_key(|m| (m.r1, m.c1, m.r2, m.c2));
    extras.hidden_cols.sort_unstable();
    extras.hidden_cols.dedup();
    extras.hidden_rows.sort_unstable();
    extras.hidden_rows.dedup();
    extras.page_setup.header = extras.page_setup.header.replace("&&", "&");
    extras.page_setup.footer = extras.page_setup.footer.replace("&&", "&");

    let sheet_base_dir = sheet_part
        .rsplit_once('/')
        .map(|(dir, _)| dir)
        .unwrap_or("");
    let rels = read_relationships(zip, sheet_part);
    let mut drawing_targets: Vec<String> = Vec::new();
    let mut comments_target: Option<String> = None;
    for (_, (typ, target)) in &rels {
        if typ.ends_with("/comments") && comments_target.is_none() {
            comments_target = Some(target.clone());
        } else if typ.ends_with("/drawing") {
            drawing_targets.push(target.clone());
        }
    }
    // Legacy notes (comments) are stored in a related comments part.
    {
        if let Some(target) = comments_target {
            let comments_part = join_zip_path(sheet_base_dir, &target);
            if let Some(comments_xml) = zip_text(zip, &comments_part) {
                let mut current_ref: Option<String> = None;
                let mut current_text = String::new();
                let mut in_text = false;
                let mut comment_reader = quick_xml::Reader::from_str(&comments_xml);
                loop {
                    match comment_reader.read_event() {
                        Ok(Event::Start(e)) => match e.local_name().as_ref() {
                            "comment" => {
                                current_ref = attr_value(&e, "ref");
                                current_text.clear();
                            }
                            "t" => in_text = true,
                            _ => {}
                        },
                        Ok(Event::Empty(e)) => {
                            if e.local_name().as_ref() == "comment" {
                                if let Some(reference) = attr_value(&e, "ref") {
                                    if let Some((row, col)) = parse_a1(&reference) {
                                        extras.notes.insert(cell_key(row, col), String::new());
                                    }
                                }
                            }
                        }
                        Ok(Event::End(e)) => match e.local_name().as_ref() {
                            "t" => in_text = false,
                            "comment" => {
                                if let Some(reference) = current_ref.take() {
                                    if let Some((row, col)) = parse_a1(&reference) {
                                        extras.notes.insert(cell_key(row, col), current_text.trim().to_string());
                                    }
                                }
                                current_text.clear();
                            }
                            _ => {}
                        },
                        Ok(Event::Text(e)) => {
                            if in_text {
                                current_text.push_str(&e.xml_content(XmlVersion::Implicit1_0));
                            }
                        }
                        Ok(Event::GeneralRef(e)) => {
                            if in_text {
                                let raw = e.xml_content(XmlVersion::Implicit1_0);
                                let resolved = raw
                                    .strip_prefix('#')
                                    .and_then(|n| n.strip_suffix(';'))
                                    .and_then(|n| n.parse::<u32>().ok())
                                    .and_then(char::from_u32)
                                    .map(|c| c.to_string())
                                    .unwrap_or_else(|| resolve_entity(&raw).to_string());
                                current_text.push_str(&resolved);
                            }
                        }
                        Ok(Event::Eof) => break,
                        Err(_) => break,
                        _ => {}
                    }
                }
            }
        }
    }
    for target in drawing_targets {
        let drawing_part = join_zip_path(sheet_base_dir, &target);
        let (charts, images) = parse_drawing_visuals(zip, &drawing_part);
        extras.charts.extend(charts);
        extras.images.extend(images);
    }
    extras
}

#[derive(Default)]
struct XlsxIndex {
    entries: Vec<(String, String)>,
    named_ranges: Vec<NamedRange>,
    print_areas: HashMap<usize, String>,
    print_titles: HashMap<usize, String>,
    active_sheet: usize,
}

fn read_xlsx_index(zip: &mut zip::ZipArchive<File>) -> XlsxIndex {
    let mut index = XlsxIndex::default();
    let Some(wb_xml) = zip_text(zip, "xl/workbook.xml") else {
        return index;
    };
    let Some(rels_xml) = zip_text(zip, "xl/_rels/workbook.xml.rels") else {
        return index;
    };
    let mut targets: HashMap<String, String> = HashMap::new();
    let mut rel_reader = quick_xml::Reader::from_str(&rels_xml);
    loop {
        match rel_reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                if e.local_name().as_ref() == "Relationship" {
                    if let (Some(id), Some(target)) =
                        (attr_value(&e, "Id"), attr_value(&e, "Target"))
                    {
                        targets.insert(id, target);
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    let mut sheet_rids: Vec<(String, String)> = Vec::new();
    let mut in_defined_names = false;
    let mut current_print: Option<(String, usize)> = None;
    let mut current_named: Option<String> = None;
    let mut current_text = String::new();
    let mut wb_reader = quick_xml::Reader::from_str(&wb_xml);
    loop {
        match wb_reader.read_event() {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                "workbookView" => {
                    if let Some(tab) = attr_value(&e, "activeTab")
                        .and_then(|v| v.trim().parse::<usize>().ok())
                    {
                        index.active_sheet = tab;
                    }
                }
                "sheet" => {
                    if let (Some(name), Some(rid)) =
                        (attr_value(&e, "name"), attr_value(&e, "id"))
                    {
                        sheet_rids.push((name, rid));
                    }
                }
                "definedNames" => in_defined_names = true,
                "definedName" if in_defined_names => {
                    let name = attr_value(&e, "name").unwrap_or_default();
                    let local_idx = attr_value(&e, "localSheetId")
                        .and_then(|v| v.trim().parse::<usize>().ok());
                    if matches!(name.as_str(), "_xlnm.Print_Area" | "_xlnm.Print_Titles") {
                        current_print = local_idx.map(|idx| (name, idx));
                        current_named = None;
                    } else if name.starts_with("_xlnm.") || local_idx.is_some() {
                        current_print = None;
                        current_named = None;
                    } else {
                        current_print = None;
                        current_named = Some(name);
                    }
                    current_text.clear();
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                "workbookView" => {
                    if let Some(tab) = attr_value(&e, "activeTab")
                        .and_then(|v| v.trim().parse::<usize>().ok())
                    {
                        index.active_sheet = tab;
                    }
                }
                "sheet" => {
                    if let (Some(name), Some(rid)) =
                        (attr_value(&e, "name"), attr_value(&e, "id"))
                    {
                        sheet_rids.push((name, rid));
                    }
                }
                _ => {}
            },
            Ok(Event::Text(e)) => {
                if current_print.is_some() || current_named.is_some() {
                    current_text.push_str(&e.xml_content(XmlVersion::Implicit1_0));
                }
            }
            Ok(Event::GeneralRef(e)) => {
                if current_print.is_some() || current_named.is_some() {
                    let raw = e.xml_content(XmlVersion::Implicit1_0);
                    current_text.push_str(&decode_general_ref(&raw));
                }
            }
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                "definedName" => {
                    let text = current_text.trim().to_string();
                    if !text.is_empty() {
                        if let Some((name, idx)) = current_print.take() {
                            if name == "_xlnm.Print_Area" {
                                index.print_areas.insert(idx, text);
                            } else {
                                index.print_titles.insert(idx, text);
                            }
                        } else if let Some(name) = current_named.take() {
                            let refers_to = text.trim_start_matches('=').to_string();
                            if !name.trim().is_empty() && !refers_to.is_empty() {
                                index.named_ranges.push(NamedRange {
                                    name: name.trim().to_string(),
                                    refers_to,
                                });
                            }
                        }
                    }
                    current_print = None;
                    current_named = None;
                    current_text.clear();
                }
                "definedNames" => in_defined_names = false,
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    for (name, rid) in sheet_rids {
        if let Some(target) = targets.get(&rid) {
            index
                .entries
                .push((name, join_zip_path("xl", target)));
        }
    }
    index
}

fn apply_xlsx_print_overrides(extras: &mut SheetExtras, index: &XlsxIndex, idx: usize) {
    if let Some(raw) = index.print_areas.get(&idx) {
        if let Some(area) = normalize_defined_range(raw) {
            extras.page_setup.print_area = area;
        }
    }
    if let Some(raw) = index.print_titles.get(&idx) {
        if print_titles_repeat_first_row(raw) {
            extras.page_setup.repeat_header_row = true;
        }
    }
}

const XLSX_MAX_IMPORT_ROWS: u32 = 100_000;
const XLSX_MAX_IMPORT_COLS: u32 = 4_096;

fn data_ref_to_string(cell: &DataRef<'_>) -> String {
    match cell {
        DataRef::String(s) => s.clone(),
        DataRef::SharedString(s) => (*s).to_string(),
        DataRef::Int(v) => v.to_string(),
        DataRef::Float(v) => {
            if v.fract() == 0.0 {
                format!("{}", *v as i64)
            } else {
                v.to_string()
            }
        }
        DataRef::Bool(v) => v.to_string(),
        DataRef::DateTime(dt) => format!("{}", dt),
        DataRef::DateTimeIso(s) | DataRef::DurationIso(s) => s.clone(),
        DataRef::Empty => String::new(),
        DataRef::Error(e) => format!("{e:?}"),
    }
}

fn strip_style_baseline(
    mut meta: SheetCellStyle,
    baseline: &Option<SheetCellStyle>,
) -> Option<SheetCellStyle> {
    if let Some(base) = baseline {
        if meta.bold == base.bold {
            meta.bold = None;
        }
        if meta.italic == base.italic {
            meta.italic = None;
        }
        if meta.underline == base.underline {
            meta.underline = None;
        }
        if meta.strikethrough == base.strikethrough {
            meta.strikethrough = None;
        }
        if meta.align == base.align {
            meta.align = None;
        }
        if meta.color == base.color {
            meta.color = None;
        }
        if meta.bg == base.bg {
            meta.bg = None;
        }
        if meta.num_fmt == base.num_fmt {
            meta.num_fmt = None;
        }
        if meta.decimals == base.decimals {
            meta.decimals = None;
        }
        if meta.wrap == base.wrap {
            meta.wrap = None;
        }
        if meta.border == base.border {
            meta.border = None;
        }
        if meta.border_top == base.border_top {
            meta.border_top = None;
        }
        if meta.border_right == base.border_right {
            meta.border_right = None;
        }
        if meta.border_bottom == base.border_bottom {
            meta.border_bottom = None;
        }
        if meta.border_left == base.border_left {
            meta.border_left = None;
        }
        if meta.valign == base.valign {
            meta.valign = None;
        }
        if meta.indent == base.indent {
            meta.indent = None;
        }
        if meta.rotation == base.rotation {
            meta.rotation = None;
        }
        if meta.shrink == base.shrink {
            meta.shrink = None;
        }
        if meta.locked == base.locked {
            meta.locked = None;
        }
        if meta.font_family == base.font_family {
            meta.font_family = None;
        }
        if meta.font_size == base.font_size {
            meta.font_size = None;
        }
    }
    if meta == SheetCellStyle::default() {
        None
    } else {
        Some(meta)
    }
}

fn build_xlsx_sheet<R: Read + std::io::Seek>(
    workbook: &mut Xlsx<R>,
    name: &str,
    extras: SheetExtras,
) -> Result<SheetData, Box<dyn Error + Send + Sync>> {
    let mut sheet = SheetData {
        name: name.to_string(),
        row_aligned: true,
        ..Default::default()
    };
    let mut rows: Vec<Vec<String>> = Vec::new();
    let mut max_row: u32 = 60;
    let mut max_col: u32 = 12;
    let mut shared_templates: HashMap<usize, (String, (u32, u32))> = HashMap::new();

    {
        let mut reader = workbook.worksheet_cells_reader(name)?;
        let style_palette: Vec<Style> = reader.styles().to_vec();
        let baseline_style = style_palette.first().and_then(calamine_style_to_meta);
        let mut style_meta_cache: HashMap<usize, Option<SheetCellStyle>> = HashMap::new();

        while let Some(record) = reader.next_cell_with_formula_metadata()? {
            let (r, c) = record.pos;
            if r >= XLSX_MAX_IMPORT_ROWS || c >= XLSX_MAX_IMPORT_COLS {
                continue;
            }
            let value_text = data_ref_to_string(&record.value);
            let mut formula_text: Option<String> = None;
            if let Some(meta) = record.formula {
                match meta {
                    XlsxFormulaMetadata::Normal { formula } => {
                        let normalized = normalize_formula(&formula);
                        if !normalized.is_empty() {
                            formula_text = Some(normalized);
                        }
                    }
                    XlsxFormulaMetadata::Shared {
                        shared_index,
                        range,
                        formula,
                    } => {
                        let start = range.map(|d| d.start).unwrap_or((r, c));
                        let normalized = normalize_formula(&formula);
                        if !normalized.is_empty() {
                            formula_text = Some(normalized);
                        }
                        shared_templates.insert(shared_index, (formula, start));
                    }
                    XlsxFormulaMetadata::SharedDerived { shared_index } => {
                        if let Some((template, start)) = shared_templates.get(&shared_index) {
                            if let Ok(expanded) = expand_shared_formula(template, *start, (r, c)) {
                                let normalized = normalize_formula(&expanded);
                                if !normalized.is_empty() {
                                    formula_text = Some(normalized);
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            if value_text.is_empty() && formula_text.is_none() {
                continue;
            }
            let ri = r as usize;
            let ci = c as usize;
            if rows.len() <= ri {
                rows.resize_with(ri + 1, Vec::new);
            }
            if rows[ri].len() <= ci {
                rows[ri].resize(ci + 1, String::new());
            }
            if !value_text.is_empty() {
                rows[ri][ci] = value_text;
            }
            max_row = max_row.max(r.saturating_add(1));
            max_col = max_col.max(c.saturating_add(1));
            if let Some(formula) = formula_text {
                sheet.formulas.insert(cell_key(r, c), formula);
            }
        }

        for m in extras.merges.clone() {
            max_row = max_row.max(m.r2.saturating_add(1).min(XLSX_MAX_IMPORT_ROWS));
            max_col = max_col.max(m.c2.saturating_add(1).min(XLSX_MAX_IMPORT_COLS));
            sheet.merges.push(m);
        }
        for key in extras.notes.keys().chain(extras.validations.keys()) {
            if let Some((r, c)) = parse_cell_key(key) {
                max_row = max_row.max(r.saturating_add(1).min(XLSX_MAX_IMPORT_ROWS));
                max_col = max_col.max(c.saturating_add(1).min(XLSX_MAX_IMPORT_COLS));
            }
        }
        for key in &extras.explicit_col_widths {
            if *key < XLSX_MAX_IMPORT_COLS {
                max_col = max_col.max(key.saturating_add(1));
            }
        }
        for row in extras.row_heights.keys() {
            if *row < XLSX_MAX_IMPORT_ROWS {
                max_row = max_row.max(row.saturating_add(1));
            }
        }
        for col in &extras.hidden_cols {
            if *col < XLSX_MAX_IMPORT_COLS {
                max_col = max_col.max(col.saturating_add(1));
            }
        }
        for row in &extras.hidden_rows {
            if *row < XLSX_MAX_IMPORT_ROWS {
                max_row = max_row.max(row.saturating_add(1));
            }
        }

        for (r, c, sid) in extras.style_cells.iter().copied() {
            if r >= XLSX_MAX_IMPORT_ROWS || c >= XLSX_MAX_IMPORT_COLS {
                continue;
            }
            let meta = style_meta_cache
                .entry(sid)
                .or_insert_with(|| {
                    style_palette
                        .get(sid)
                        .and_then(calamine_style_to_meta)
                        .and_then(|meta| strip_style_baseline(meta, &baseline_style))
                })
                .clone();
            if let Some(meta) = meta {
                max_row = max_row.max(r.saturating_add(1));
                max_col = max_col.max(c.saturating_add(1));
                sheet.styles.insert(cell_key(r, c), meta);
            }
        }
    }

    sheet.merges.sort_by_key(|m| (m.r1, m.c1, m.r2, m.c2));

    let final_rows = max_row as usize;
    if rows.len() < final_rows {
        rows.resize_with(final_rows, Vec::new);
    } else if rows.len() > final_rows {
        rows.truncate(final_rows);
    }
    for row in rows.iter_mut() {
        while row.last().map(|s| s.is_empty()).unwrap_or(false) {
            row.pop();
        }
    }

    sheet.columns = (0..max_col as usize).map(col_index_to_letter).collect();
    sheet.rows = rows;
    for (idx, px) in extras.col_widths {
        if idx < max_col {
            sheet.col_widths.insert(col_index_to_letter(idx as usize), px);
        }
    }
    for (idx, px) in extras.row_heights {
        sheet.row_heights.insert(idx.to_string(), px);
    }
    sheet.hidden_cols = extras
        .hidden_cols
        .iter()
        .map(|idx| col_index_to_letter(*idx as usize))
        .collect();
    sheet.hidden_rows = extras.hidden_rows;
    sheet.notes = extras.notes;
    sheet.validations = extras.validations;
    sheet.cf_rules = extras.cf_rules;
    sheet.freeze_cols = extras.freeze_cols;
    sheet.freeze_rows = extras.freeze_rows;
    sheet.protected = extras.protected;
    sheet.page_setup = extras.page_setup;
    sheet.charts = extras.charts;
    sheet.images = extras.images;
    sheet.tables = extras.tables;
    sheet.pivot_tables = extras.pivot_tables;
    sheet.sparklines = extras.sparklines;
    sheet.slicers = extras.slicers;
    sheet.timelines = extras.timelines;
    sheet.text_boxes = extras.text_boxes;
    sheet.shapes = extras.shapes;
    sheet.checkboxes = extras.checkboxes;
    sheet.form_controls = extras.form_controls;
    sheet.symbols = extras.symbols;
    sheet.drawings = extras.drawings;
    Ok(sheet)
}

fn read_xlsx_sheets(path: &str) -> Result<Vec<SheetData>, Box<dyn Error + Send + Sync>> {
    let file = File::open(path)?;
    let mut zip = zip::ZipArchive::new(file)?;
    let index = read_xlsx_index(&mut zip);
    if index.entries.is_empty() {
        return Err("Workbook has no sheets".into());
    }
    let dxfs = read_xlsx_dxfs(&mut zip);
    let mut workbook: Xlsx<_> = open_workbook(path)?;
    let mut out = Vec::new();
    for (part_idx, (name, part)) in index.entries.iter().enumerate() {
        let mut extras = read_xlsx_sheet_extras(&mut zip, part, &dxfs);
        apply_xlsx_print_overrides(&mut extras, &index, part_idx);
        out.push(build_xlsx_sheet(&mut workbook, name, extras)?);
    }
    if out.is_empty() {
        return Err("Workbook has no sheets".into());
    }
    Ok(out)
}

fn compatibility_warnings_for_parts(parts: &[String]) -> Vec<String> {
    let has_prefix = |prefix: &str| parts.iter().any(|part| part.starts_with(prefix));
    let has_name = |name: &str| parts.iter().any(|part| part == name);
    let mut warnings = Vec::new();
    if has_name("xl/vbaproject.bin") {
        warnings.push("VBA macros are not preserved; saving removes the macro project.".to_string());
    }
    if has_prefix("xl/pivottables/") || has_prefix("xl/pivotcache/") {
        warnings.push("PivotTables and PivotCaches are not supported and will be lost on save.".to_string());
    }
    if has_prefix("xl/tables/") {
        warnings.push("Excel Tables are not supported and will be lost on save.".to_string());
    }
    if has_prefix("xl/charts/") {
        warnings.push("Embedded charts are read-only and will be lost on save.".to_string());
    }
    if parts.iter().any(|part| part.starts_with("xl/drawings/") && !part.ends_with(".vml")) {
        warnings.push("Shapes and drawing objects are not supported and may be lost on save.".to_string());
    }
    if has_prefix("xl/media/") {
        warnings.push("Embedded images and media are read-only and will be lost on save.".to_string());
    }
    if has_prefix("xl/threadedcomments/") || has_name("xl/persons/person.xml") {
        warnings.push("Threaded comments and mentions are not supported and will be lost on save.".to_string());
    }
    if has_prefix("xl/externallinks/") {
        warnings.push("External workbook links are not supported and will be lost on save.".to_string());
    }
    if has_prefix("xl/slicers/") || has_prefix("xl/slicercaches/") || has_prefix("xl/timelines/") {
        warnings.push("Slicers and timelines are not supported and will be lost on save.".to_string());
    }
    if has_prefix("xl/ctrlprops/") || has_prefix("xl/activex/") || has_prefix("xl/embeddings/") {
        warnings.push("Form controls, ActiveX and embedded objects are not supported and will be lost on save.".to_string());
    }
    if has_prefix("xl/richdata/") {
        warnings.push("Rich data types are not supported and will be lost on save.".to_string());
    }
    warnings
}

fn detect_xlsx_compatibility_warnings(zip: &mut zip::ZipArchive<File>) -> Vec<String> {
    let mut parts = Vec::with_capacity(zip.len());
    for index in 0..zip.len() {
        if let Ok(entry) = zip.by_index(index) {
            if let Ok(name) = entry.name() {
                parts.push(name.replace('\\', "/").to_ascii_lowercase());
            }
        }
    }
    compatibility_warnings_for_parts(&parts)
}

fn legacy_format_warnings(path: &str) -> Vec<String> {
    let lower = path.to_ascii_lowercase();
    if lower.ends_with(".xls") {
        vec!["Legacy .xls files are imported; formatting, formulas and objects may be simplified and saving requires .xlsx.".to_string()]
    } else if lower.ends_with(".ods") {
        vec!["OpenDocument (.ods) files are imported; ODF-specific features may be simplified and saving requires .xlsx.".to_string()]
    } else {
        Vec::new()
    }
}

fn read_xlsx_workbook_summary(path: &str) -> Result<WorkbookSummary, Box<dyn Error + Send + Sync>> {
    let file = File::open(path)?;
    let mut zip = zip::ZipArchive::new(file)?;
    let mut compatibility_warnings = detect_xlsx_compatibility_warnings(&mut zip);
    if path.to_ascii_lowercase().ends_with(".xlsm")
        && !compatibility_warnings
            .iter()
            .any(|warning| warning.to_ascii_lowercase().contains("macro"))
    {
        compatibility_warnings.push(
            "Macro-enabled workbook (.xlsm): saving here converts it to .xlsx without macros."
                .to_string(),
        );
    }
    let index = read_xlsx_index(&mut zip);
    if index.entries.is_empty() {
        return Err("Workbook has no sheets".into());
    }
    let active_sheet_index = index.active_sheet.min(index.entries.len() - 1);
    Ok(WorkbookSummary {
        sheets: index.entries.into_iter().map(|(name, _)| name).collect(),
        named_ranges: index.named_ranges,
        active_sheet_index,
        compatibility_warnings,
    })
}

fn read_xlsx_sheet_at(
    path: &str,
    sheet_index: usize,
) -> Result<SheetData, Box<dyn Error + Send + Sync>> {
    let (name, extras) = {
        let file = File::open(path)?;
        let mut zip = zip::ZipArchive::new(file)?;
        let index = read_xlsx_index(&mut zip);
        let Some((name, part)) = index.entries.get(sheet_index).cloned() else {
            return Err(format!("Sheet index {sheet_index} is out of range").into());
        };
        let dxfs = read_xlsx_dxfs(&mut zip);
        let mut extras = read_xlsx_sheet_extras(&mut zip, &part, &dxfs);
        apply_xlsx_print_overrides(&mut extras, &index, sheet_index);
        (name, extras)
    };
    let mut workbook: Xlsx<_> = open_workbook(path)?;
    build_xlsx_sheet(&mut workbook, &name, extras)
}

pub fn read_workbook_summary(path: &str) -> Result<WorkbookSummary, Box<dyn Error + Send + Sync>> {
    let lower = path.to_lowercase();
    if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        read_xlsx_workbook_summary(path)
    } else if lower.ends_with(".xls") || lower.ends_with(".ods") {
        let workbook = open_workbook_auto(path)?;
        let sheets = workbook.sheet_names();
        if sheets.is_empty() {
            return Err("Workbook has no sheets".into());
        }
        Ok(WorkbookSummary {
            sheets,
            named_ranges: Vec::new(),
            active_sheet_index: 0,
            compatibility_warnings: legacy_format_warnings(path),
        })
    } else {
        Err("Multi-sheet read supports .xlsx/.xlsm/.xls/.ods (use read_spreadsheet for CSV)".into())
    }
}

pub fn read_workbook_sheet(
    path: &str,
    sheet_index: usize,
) -> Result<SheetData, Box<dyn Error + Send + Sync>> {
    let lower = path.to_lowercase();
    if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        read_xlsx_sheet_at(path, sheet_index)
    } else if lower.ends_with(".xls") || lower.ends_with(".ods") {
        let mut sheets = read_other_workbook_sheets(path)?;
        if sheet_index < sheets.len() {
            Ok(sheets.swap_remove(sheet_index))
        } else {
            Err(format!("Sheet index {sheet_index} is out of range").into())
        }
    } else {
        Err("Multi-sheet read supports .xlsx/.xlsm/.xls/.ods (use read_spreadsheet for CSV)".into())
    }
}

pub fn read_workbook_open(
    path: &str,
    sheet_index: Option<usize>,
) -> Result<WorkbookOpenData, Box<dyn Error + Send + Sync>> {
    let lower = path.to_lowercase();
    if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        let file = File::open(path)?;
        let mut zip = zip::ZipArchive::new(file)?;
        let mut compatibility_warnings = detect_xlsx_compatibility_warnings(&mut zip);
        if lower.ends_with(".xlsm")
            && !compatibility_warnings
                .iter()
                .any(|warning| warning.to_ascii_lowercase().contains("macro"))
        {
            compatibility_warnings.push(
                "Macro-enabled workbook (.xlsm): saving here converts it to .xlsx without macros."
                    .to_string(),
            );
        }
        let index = read_xlsx_index(&mut zip);
        if index.entries.is_empty() {
            return Err("Workbook has no sheets".into());
        }
        let active_sheet_index = index.active_sheet.min(index.entries.len() - 1);
        let target = sheet_index.unwrap_or(active_sheet_index).min(index.entries.len() - 1);
        let (name, part) = index
            .entries
            .get(target)
            .cloned()
            .ok_or_else(|| format!("Sheet index {target} is out of range"))?;
        let dxfs = read_xlsx_dxfs(&mut zip);
        let mut extras = read_xlsx_sheet_extras(&mut zip, &part, &dxfs);
        apply_xlsx_print_overrides(&mut extras, &index, target);
        let sheet_names: Vec<String> = index.entries.iter().map(|(n, _)| n.clone()).collect();
        let named_ranges = index.named_ranges.clone();
        drop(zip);
        let mut workbook: Xlsx<_> = open_workbook(path)?;
        let sheet = build_xlsx_sheet(&mut workbook, &name, extras)?;
        Ok(WorkbookOpenData {
            summary: WorkbookSummary {
                sheets: sheet_names,
                named_ranges,
                active_sheet_index,
                compatibility_warnings,
            },
            sheet_index: target,
            sheet,
        })
    } else if lower.ends_with(".xls") || lower.ends_with(".ods") {
        let workbook = open_workbook_auto(path)?;
        let sheets = workbook.sheet_names().to_owned();
        if sheets.is_empty() {
            return Err("Workbook has no sheets".into());
        }
        let target = sheet_index.unwrap_or(0).min(sheets.len() - 1);
        // For legacy formats we still parse via the existing path.
        let mut all = read_other_workbook_sheets(path)?;
        let sheet = if target < all.len() {
            all.swap_remove(target)
        } else {
            return Err(format!("Sheet index {target} is out of range").into());
        };
        let named_ranges = Vec::new();
        let compatibility_warnings = legacy_format_warnings(path);
        Ok(WorkbookOpenData {
            summary: WorkbookSummary {
                sheets,
                named_ranges,
                active_sheet_index: 0,
                compatibility_warnings,
            },
            sheet_index: target,
            sheet,
        })
    } else {
        Err("Multi-sheet read supports .xlsx/.xlsm/.xls/.ods (use read_spreadsheet for CSV)".into())
    }
}

fn read_other_workbook_sheets(path: &str) -> Result<Vec<SheetData>, Box<dyn Error + Send + Sync>> {
    let mut workbook = open_workbook_auto(path)?;
    let sheet_names = workbook.sheet_names().to_owned();
    let mut out = Vec::new();
    for name in sheet_names {
        let range = match workbook.worksheet_range(&name) {
            Ok(r) => r,
            Err(_) => continue,
        };
        let mut rows_iter = range.rows();
        let Some(header_row) = rows_iter.next() else {
            out.push(SheetData {
                name,
                ..Default::default()
            });
            continue;
        };
        let columns: Vec<String> = header_row
            .iter()
            .enumerate()
            .map(|(i, cell)| match cell {
                Data::String(s) if !s.trim().is_empty() => s.trim().to_string(),
                Data::Int(v) => v.to_string(),
                Data::Float(v) => v.to_string(),
                Data::Bool(v) => v.to_string(),
                _ => format!("col_{i}"),
            })
            .collect();
        let mut rows: Vec<Vec<String>> = Vec::new();
        for r in rows_iter {
            let mut row: Vec<String> = Vec::with_capacity(columns.len());
            for i in 0..columns.len() {
                let val = match r.get(i) {
                    Some(cell) => data_to_string(cell),
                    None => String::new(),
                };
                row.push(val);
            }
            rows.push(row);
        }
        out.push(SheetData {
            name,
            columns,
            rows,
            ..Default::default()
        });
    }
    if out.is_empty() {
        return Err("Workbook has no sheets".into());
    }
    Ok(out)
}

pub fn read_workbook_sheets(path: &str) -> Result<Vec<SheetData>, Box<dyn Error + Send + Sync>> {
    let lower = path.to_lowercase();
    if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        return read_xlsx_sheets(path);
    }
    if lower.ends_with(".xls") || lower.ends_with(".ods") {
        return read_other_workbook_sheets(path);
    }
    Err("Multi-sheet read supports .xlsx/.xlsm/.xls/.ods (use read_spreadsheet for CSV)".into())
}

fn read_xlsx_named_ranges(path: &str) -> Vec<NamedRange> {
    let Ok(file) = File::open(path) else {
        return Vec::new();
    };
    let Ok(mut zip) = zip::ZipArchive::new(file) else {
        return Vec::new();
    };
    let Some(wb_xml) = zip_text(&mut zip, "xl/workbook.xml") else {
        return Vec::new();
    };
    let mut out = Vec::new();
    let mut reader = quick_xml::Reader::from_str(&wb_xml);
    let mut in_defined_names = false;
    let mut current_name: Option<String> = None;
    let mut current_text = String::new();
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                "definedNames" => in_defined_names = true,
                "definedName" if in_defined_names => {
                    let name = attr_value(&e, "name").unwrap_or_default();
                    if name.starts_with("_xlnm.") || attr_value(&e, "localSheetId").is_some() {
                        current_name = None;
                    } else {
                        current_name = Some(name);
                    }
                    current_text.clear();
                }
                _ => {}
            },
            Ok(Event::Text(e)) => {
                if current_name.is_some() {
                    current_text.push_str(&e.xml_content(XmlVersion::Implicit1_0));
                }
            }
            Ok(Event::GeneralRef(e)) => {
                if current_name.is_some() {
                    let raw = e.xml_content(XmlVersion::Implicit1_0);
                    let resolved = raw
                        .strip_prefix('#')
                        .and_then(|n| n.strip_suffix(';'))
                        .and_then(|n| n.parse::<u32>().ok())
                        .and_then(char::from_u32)
                        .map(|c| c.to_string())
                        .unwrap_or_else(|| resolve_entity(&raw).to_string());
                    current_text.push_str(&resolved);
                }
            }
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                "definedName" => {
                    if let Some(name) = current_name.take() {
                        let refers_to = current_text.trim().trim_start_matches('=').to_string();
                        if !name.trim().is_empty() && !refers_to.is_empty() {
                            out.push(NamedRange {
                                name: name.trim().to_string(),
                                refers_to,
                            });
                        }
                    }
                    current_text.clear();
                }
                "definedNames" => in_defined_names = false,
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    out
}

pub fn read_workbook_data(path: &str) -> Result<WorkbookData, Box<dyn Error + Send + Sync>> {
    let lower = path.to_lowercase();
    let sheets = if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        read_xlsx_sheets(path)?
    } else if lower.ends_with(".xls") || lower.ends_with(".ods") {
        read_other_workbook_sheets(path)?
    } else {
        return Err("Multi-sheet read supports .xlsx/.xlsm/.xls/.ods (use read_spreadsheet for CSV)".into());
    };
    let named_ranges = if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        read_xlsx_named_ranges(path)
    } else {
        Vec::new()
    };
    Ok(WorkbookData {
        sheets,
        named_ranges,
    })
}

fn sheet_col_key_to_index(sheet: &SheetData, key: &str) -> Option<u32> {
    if let Some(pos) = sheet.columns.iter().position(|c| c == key) {
        return Some(pos as u32);
    }
    letter_to_col_index(key).map(|v| v as u32)
}

fn write_workbook_value(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    row: u32,
    col: u16,
    val: &str,
    format: Option<&Format>,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    if let Ok(i) = val.parse::<i64>() {
        if let Some(fmt) = format {
            worksheet.write_number_with_format(row, col, i as f64, fmt)?;
        } else {
            worksheet.write_number(row, col, i as f64)?;
        }
    } else if let Ok(f) = val.parse::<f64>() {
        if f.is_finite() {
            if let Some(fmt) = format {
                worksheet.write_number_with_format(row, col, f, fmt)?;
            } else {
                worksheet.write_number(row, col, f)?;
            }
        } else if let Some(fmt) = format {
            worksheet.write_string_with_format(row, col, val, fmt)?;
        } else {
            worksheet.write_string(row, col, val)?;
        }
    } else if val.eq_ignore_ascii_case("true") {
        if let Some(fmt) = format {
            worksheet.write_boolean_with_format(row, col, true, fmt)?;
        } else {
            worksheet.write_boolean(row, col, true)?;
        }
    } else if val.eq_ignore_ascii_case("false") {
        if let Some(fmt) = format {
            worksheet.write_boolean_with_format(row, col, false, fmt)?;
        } else {
            worksheet.write_boolean(row, col, false)?;
        }
    } else if let Some(fmt) = format {
        worksheet.write_string_with_format(row, col, val, fmt)?;
    } else {
        worksheet.write_string(row, col, val)?;
    }
    Ok(())
}

fn formula_result_text(val: &str) -> String {
    if val.eq_ignore_ascii_case("true") {
        "TRUE".to_string()
    } else if val.eq_ignore_ascii_case("false") {
        "FALSE".to_string()
    } else {
        val.to_string()
    }
}

fn truncate_utf16(s: &str, max_units: usize) -> String {
    let mut out = String::new();
    let mut units = 0usize;
    for ch in s.chars() {
        let u = ch.len_utf16();
        if units + u > max_units {
            break;
        }
        out.push(ch);
        units += u;
    }
    out
}

fn write_sheet_validations(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    sheet: &SheetData,
    row_shift: u32,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    let mut keys: Vec<&String> = sheet.validations.keys().collect();
    keys.sort();
    for key in keys {
        let rule = &sheet.validations[key];
        let Some((r, c)) = parse_cell_key(key) else {
            continue;
        };
        let wr = r.saturating_add(row_shift);
        if wr >= 1_048_576 || c > u16::MAX as u32 {
            continue;
        }
        let allow_blank = rule.allow_blank.unwrap_or(false);
        let mut dv = DataValidation::new().ignore_blank(allow_blank);
        match rule.kind.as_str() {
            "list" => {
                let mut values: Vec<String> = rule.values.clone().unwrap_or_default();
                values.retain(|v| !v.is_empty());
                if values.is_empty() {
                    continue;
                }
                let joined_len = |vals: &[String]| -> usize {
                    vals.iter()
                        .map(|v| v.chars().map(|c| c.len_utf16()).sum::<usize>() + 1)
                        .sum::<usize>()
                        .saturating_sub(1)
                };
                while values.len() > 1 && joined_len(&values) > 255 {
                    values.pop();
                }
                if joined_len(&values) > 255 {
                    continue;
                }
                let refs: Vec<&str> = values.iter().map(String::as_str).collect();
                dv = dv.allow_list_strings(&refs)?;
            }
            "number" => {
                let min = rule.min.filter(|v| v.is_finite());
                let max = rule.max.filter(|v| v.is_finite());
                dv = match (min, max) {
                    (Some(lo), Some(hi)) => {
                        dv.allow_decimal_number(DataValidationRule::Between(lo, hi))
                    }
                    (Some(lo), None) => {
                        dv.allow_decimal_number(DataValidationRule::GreaterThanOrEqualTo(lo))
                    }
                    (None, Some(hi)) => {
                        dv.allow_decimal_number(DataValidationRule::LessThanOrEqualTo(hi))
                    }
                    (None, None) => dv.allow_any_value(),
                };
            }
            "text" => {
                let to_len = |v: f64| v.max(0.0).min(u32::MAX as f64).round() as u32;
                let min = rule.min.filter(|v| v.is_finite()).map(to_len);
                let max = rule.max.filter(|v| v.is_finite()).map(to_len);
                dv = match (min, max) {
                    (Some(lo), Some(hi)) => {
                        dv.allow_text_length(DataValidationRule::Between(lo, hi))
                    }
                    (Some(lo), None) => {
                        dv.allow_text_length(DataValidationRule::GreaterThanOrEqualTo(lo))
                    }
                    (None, Some(hi)) => {
                        dv.allow_text_length(DataValidationRule::LessThanOrEqualTo(hi))
                    }
                    (None, None) => dv.allow_any_value(),
                };
            }
            _ => continue,
        }
        if let Some(msg) = rule
            .message
            .as_deref()
            .map(str::trim)
            .filter(|m| !m.is_empty())
        {
            let msg = truncate_utf16(msg, 255);
            dv = dv.set_error_message(msg)?;
        }
        worksheet.add_data_validation(wr, c as u16, wr, c as u16, &dv)?;
    }
    Ok(())
}

fn write_sheet_conditional_formats(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    sheet: &SheetData,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    for rule in &sheet.cf_rules {
        let op = rule.op.trim();
        let is_text = matches!(op, "contains" | "notContains" | "beginsWith" | "endsWith");
        let is_blank = matches!(op, "blank" | "notBlank");
        let is_error = matches!(op, "error" | "notError");
        let is_cell = matches!(
            op,
            "gt" | "gte" | "lt" | "lte" | "eq" | "neq" | "between" | "notBetween"
        );
        if !(is_text || is_blank || is_error || is_cell) {
            continue;
        }
        let sqref = scope_to_sqref(rule.scope.as_deref());
        if sqref.is_empty() {
            continue;
        }
        let mut fmt = Format::new();
        if let Some(color) = parse_hex_color(&rule.color) {
            fmt = fmt.set_font_color(color);
        }
        if let Some(bg) = parse_hex_color(&rule.bg) {
            fmt = fmt.set_background_color(bg);
        }
        if rule.bold == Some(true) {
            fmt = fmt.set_bold();
        }
        if rule.italic == Some(true) {
            fmt = fmt.set_italic();
        }
        if is_text {
            let text_rule = match op {
                "contains" => ConditionalFormatTextRule::Contains(rule.value.clone()),
                "notContains" => ConditionalFormatTextRule::DoesNotContain(rule.value.clone()),
                "beginsWith" => ConditionalFormatTextRule::BeginsWith(rule.value.clone()),
                "endsWith" => ConditionalFormatTextRule::EndsWith(rule.value.clone()),
                _ => continue,
            };
            let cf = ConditionalFormatText::new()
                .set_rule(text_rule)
                .set_format(fmt)
                .set_multi_range(sqref);
            worksheet.add_conditional_format(0, 0, 0, 0, &cf)?;
            continue;
        }
        if is_blank {
            let cf = if op == "notBlank" {
                ConditionalFormatBlank::new().invert()
            } else {
                ConditionalFormatBlank::new()
            };
            let cf = cf.set_format(fmt).set_multi_range(sqref);
            worksheet.add_conditional_format(0, 0, 0, 0, &cf)?;
            continue;
        }
        if is_error {
            let cf = if op == "notError" {
                ConditionalFormatError::new().invert()
            } else {
                ConditionalFormatError::new()
            };
            let cf = cf.set_format(fmt).set_multi_range(sqref);
            worksheet.add_conditional_format(0, 0, 0, 0, &cf)?;
            continue;
        }
        let num1 = rule
            .value
            .trim()
            .parse::<f64>()
            .ok()
            .filter(|v| v.is_finite());
        let num2 = rule
            .value2
            .as_deref()
            .unwrap_or("")
            .trim()
            .parse::<f64>()
            .ok()
            .filter(|v| v.is_finite());
        let cf = match op {
            "between" => {
                let v2 = rule.value2.clone().unwrap_or_default();
                if let (Some(a), Some(b)) = (num1, num2) {
                    ConditionalFormatCell::new().set_rule(ConditionalFormatCellRule::Between(a, b))
                } else {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::Between(rule.value.clone(), v2))
                }
            }
            "notBetween" => {
                let v2 = rule.value2.clone().unwrap_or_default();
                if let (Some(a), Some(b)) = (num1, num2) {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::NotBetween(a, b))
                } else {
                    ConditionalFormatCell::new().set_rule(
                        ConditionalFormatCellRule::NotBetween(rule.value.clone(), v2),
                    )
                }
            }
            "gt" => {
                if let Some(n) = num1 {
                    ConditionalFormatCell::new().set_rule(ConditionalFormatCellRule::GreaterThan(n))
                } else {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::GreaterThan(rule.value.clone()))
                }
            }
            "gte" => {
                if let Some(n) = num1 {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::GreaterThanOrEqualTo(n))
                } else {
                    ConditionalFormatCell::new().set_rule(
                        ConditionalFormatCellRule::GreaterThanOrEqualTo(rule.value.clone()),
                    )
                }
            }
            "lt" => {
                if let Some(n) = num1 {
                    ConditionalFormatCell::new().set_rule(ConditionalFormatCellRule::LessThan(n))
                } else {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::LessThan(rule.value.clone()))
                }
            }
            "lte" => {
                if let Some(n) = num1 {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::LessThanOrEqualTo(n))
                } else {
                    ConditionalFormatCell::new().set_rule(
                        ConditionalFormatCellRule::LessThanOrEqualTo(rule.value.clone()),
                    )
                }
            }
            "eq" => {
                if let Some(n) = num1 {
                    ConditionalFormatCell::new().set_rule(ConditionalFormatCellRule::EqualTo(n))
                } else {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::EqualTo(rule.value.clone()))
                }
            }
            "neq" => {
                if let Some(n) = num1 {
                    ConditionalFormatCell::new().set_rule(ConditionalFormatCellRule::NotEqualTo(n))
                } else {
                    ConditionalFormatCell::new()
                        .set_rule(ConditionalFormatCellRule::NotEqualTo(rule.value.clone()))
                }
            }
            _ => continue,
        };
        let cf = cf.set_format(fmt).set_multi_range(sqref);
        worksheet.add_conditional_format(0, 0, 0, 0, &cf)?;
    }
    Ok(())
}

fn apply_sheet_page_setup(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    setup: &PageSetup,
    row_shift: u32,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    if *setup == PageSetup::default() {
        return Ok(());
    }
    if setup.orientation.eq_ignore_ascii_case("landscape") {
        worksheet.set_landscape();
    } else {
        worksheet.set_portrait();
    }
    worksheet.set_paper_size(if setup.paper.eq_ignore_ascii_case("letter") {
        1
    } else {
        9
    });
    let (l, r, t, b, h, f) = page_margin_preset_values(&setup.margins);
    worksheet.set_margins(l, r, t, b, h, f);
    worksheet.set_print_scale(setup.scale.clamp(10, 400) as u16);
    worksheet.set_print_gridlines(setup.print_gridlines);
    worksheet.set_print_headings(setup.print_headings);
    if !setup.header.trim().is_empty() {
        worksheet.set_header(setup.header.replace('&', "&&"));
    }
    if !setup.footer.trim().is_empty() {
        worksheet.set_footer(setup.footer.replace('&', "&&"));
    }
    if setup.repeat_header_row {
        worksheet.set_repeat_rows(0, 0)?;
    }
    if let Some((mut r1, c1, mut r2, c2)) = parse_print_area_range(&setup.print_area) {
        r1 = (r1 + row_shift).min(1_048_575);
        r2 = (r2 + row_shift).min(1_048_575);
        if r1 <= r2 && c1 <= c2 {
            worksheet.set_print_area(r1, c1 as u16, r2, c2 as u16)?;
        }
    }
    Ok(())
}

fn unique_suffix() -> u128 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|duration| duration.as_nanos())
        .unwrap_or(0)
}

fn temp_output_path(destination: &str) -> Result<PathBuf, Box<dyn Error + Send + Sync>> {
    let dest_path = Path::new(destination);
    let file_name = dest_path
        .file_name()
        .and_then(|name| name.to_str())
        .ok_or("Invalid output path")?;
    let parent = dest_path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    Ok(parent.join(format!(
        ".{file_name}.tmp-{}-{}",
        std::process::id(),
        unique_suffix()
    )))
}

fn replace_output_file(temp: &Path, destination: &str) -> Result<(), Box<dyn Error + Send + Sync>> {
    let dest_path = Path::new(destination);
    match std::fs::rename(temp, dest_path) {
        Ok(()) => Ok(()),
        Err(first_error) => {
            if !dest_path.exists() {
                return Err(first_error.into());
            }
            // Windows refuses to rename over an existing file. Move the old
            // file aside temporarily and restore it if the replacement fails.
            let backup = dest_path.with_file_name(format!(
                ".{}.bak-{}-{}",
                dest_path
                    .file_name()
                    .and_then(|name| name.to_str())
                    .unwrap_or("file"),
                std::process::id(),
                unique_suffix()
            ));
            std::fs::rename(dest_path, &backup)?;
            match std::fs::rename(temp, dest_path) {
                Ok(()) => {
                    let _ = std::fs::remove_file(&backup);
                    Ok(())
                }
                Err(replace_error) => {
                    let _ = std::fs::rename(&backup, dest_path);
                    Err(replace_error.into())
                }
            }
        }
    }
}

/// Writes to a sibling temporary file first, then swaps it into place. A
/// failed write leaves the original destination untouched.
fn with_atomic_output<T, F>(
    destination: &str,
    write_temp: F,
) -> Result<T, Box<dyn Error + Send + Sync>>
where
    F: FnOnce(&Path) -> Result<T, Box<dyn Error + Send + Sync>>,
{
    let temp = temp_output_path(destination)?;
    match write_temp(&temp) {
        Ok(value) => {
            if let Err(error) = replace_output_file(&temp, destination) {
                let _ = std::fs::remove_file(&temp);
                return Err(error);
            }
            Ok(value)
        }
        Err(error) => {
            let _ = std::fs::remove_file(&temp);
            Err(error)
        }
    }
}

fn write_xlsx_workbook(
    path: &str,
    sheets: &[SheetData],
    named_ranges: &[NamedRange],
) -> Result<(), Box<dyn Error + Send + Sync>> {
    let mut workbook = Workbook::new();
    if sheets.is_empty() {
        let _ = workbook.add_worksheet();
    }
    let row_shifts: HashMap<String, i32> = sheets
        .iter()
        .map(|s| {
            (
                s.name.trim().to_lowercase(),
                if s.row_aligned { 0 } else { 1 },
            )
        })
        .collect();
    for (idx, sheet) in sheets.iter().enumerate() {
        let mut safe_name = if sheet.name.trim().is_empty() {
            format!("Sheet{}", idx + 1)
        } else {
            sheet.name.chars().take(31).collect::<String>()
        };
        // Excel disallows : \ / ? * [ ]
        safe_name = safe_name
            .chars()
            .map(|c| match c {
                ':' | '\\' | '/' | '?' | '*' | '[' | ']' => '_',
                _ => c,
            })
            .collect();
        if safe_name.trim().is_empty() {
            safe_name = format!("Sheet{}", idx + 1);
        }
        let worksheet = workbook.add_worksheet();
        worksheet.set_name(&safe_name)?;

        let row_shift: u32 = if sheet.row_aligned { 0 } else { 1 };

        // Header row for legacy (header-stripped, e.g. CSV-origin) sheets.
        if !sheet.row_aligned {
            for (c, name) in sheet.columns.iter().enumerate() {
                if c > u16::MAX as usize {
                    break;
                }
                worksheet.write_string(0, c as u16, name.as_str())?;
            }
        }

        // Extents.
        let mut max_row = sheet.rows.len() as u32;
        let mut max_col = sheet
            .rows
            .iter()
            .map(|r| r.len() as u32)
            .max()
            .unwrap_or(0);
        if !sheet.row_aligned {
            max_col = max_col.max(sheet.columns.len() as u32);
        }
        for key in sheet
            .styles
            .keys()
            .chain(sheet.formulas.keys())
            .chain(sheet.notes.keys())
        {
            if let Some((r, c)) = parse_cell_key(key) {
                max_row = max_row.max(r.saturating_add(1));
                max_col = max_col.max(c.saturating_add(1));
            }
        }
        for m in &sheet.merges {
            max_row = max_row.max(m.r2.saturating_add(1));
            max_col = max_col.max(m.c2.saturating_add(1));
        }

        // Column widths and hidden columns.
        for (key, width) in &sheet.col_widths {
            if let Some(col) = sheet_col_key_to_index(sheet, key) {
                if col < 16_384 {
                    let px = width.round().clamp(1.0, 1_200.0) as u32;
                    worksheet.set_column_width_pixels(col as u16, px)?;
                }
            }
        }
        for key in &sheet.hidden_cols {
            if let Some(col) = sheet_col_key_to_index(sheet, key) {
                if col < 16_384 {
                    worksheet.set_column_hidden(col as u16)?;
                }
            }
        }

        // Row heights and hidden rows.
        for (key, height) in &sheet.row_heights {
            if let Ok(r) = key.parse::<u32>() {
                let rr = r + row_shift;
                if rr < 1_048_576 {
                    let px = height.round().clamp(1.0, 500.0) as u32;
                    worksheet.set_row_height_pixels(rr, px)?;
                }
            }
        }
        for r in &sheet.hidden_rows {
            let rr = r + row_shift;
            if rr < 1_048_576 {
                worksheet.set_row_hidden(rr)?;
            }
        }

        // Merged ranges.
        let mut covered: std::collections::HashSet<(u32, u32)> =
            std::collections::HashSet::new();
        for m in &sheet.merges {
            let r1 = m.r1 + row_shift;
            let r2 = m.r2 + row_shift;
            if r1 == r2 && m.c1 == m.c2 {
                continue;
            }
            if r1 > r2 || m.c1 > m.c2 || m.c2 > u16::MAX as u32 {
                continue;
            }
            if let Err(err) =
                worksheet.merge_range(r1, m.c1 as u16, r2, m.c2 as u16, "", &Format::new())
            {
                return Err(Box::new(err));
            }
            for r in r1..=r2 {
                for c in m.c1..=m.c2 {
                    if r != r1 || c != m.c1 {
                        covered.insert((r, c));
                    }
                }
            }
        }

        // Cells: values, formulas, styles. Walk only populated cells so huge
        // sparse worksheets don't cost max_row * max_col iterations.
        let mut extra_cols_by_row: HashMap<u32, Vec<u32>> = HashMap::new();
        for key in sheet
            .styles
            .keys()
            .chain(sheet.formulas.keys())
            .chain(sheet.notes.keys())
        {
            if let Some((r, c)) = parse_cell_key(key) {
                extra_cols_by_row.entry(r).or_default().push(c);
            }
        }
        for r in 0..max_row {
            let wr = r + row_shift;
            if wr >= 1_048_576 {
                break;
            }
            let row_values = sheet.rows.get(r as usize);
            let mut cols: Vec<u32> = Vec::new();
            if let Some(row) = row_values {
                for (c, val) in row.iter().enumerate() {
                    if !val.is_empty() {
                        cols.push(c as u32);
                    }
                }
            }
            if let Some(extra) = extra_cols_by_row.get(&r) {
                cols.extend(extra.iter().copied());
            }
            if cols.is_empty() {
                continue;
            }
            cols.sort_unstable();
            cols.dedup();
            for c in cols {
                if c >= max_col || c > u16::MAX as u32 {
                    continue;
                }
                let wc = c as u16;
                if covered.contains(&(wr, c)) {
                    continue;
                }
                let key = cell_key(r, c);
                let val = row_values
                    .and_then(|row| row.get(c as usize))
                    .map(|s| s.as_str())
                    .unwrap_or("");
                let formula_src = sheet.formulas.get(&key).map(|s| s.as_str());
                let style = sheet.styles.get(&key);
                let has_note = sheet.notes.get(&key).is_some_and(|n| !n.is_empty());

                if let Some(raw_formula) = formula_src.filter(|f| !f.trim().is_empty()) {
                    let adjusted_formula =
                        shift_formula_rows(raw_formula, &sheet.name, &row_shifts);
                    let stripped = adjusted_formula.trim().trim_start_matches('=');
                    let mut formula = Formula::new(stripped);
                    if !val.is_empty() {
                        formula = formula.set_result(formula_result_text(val));
                    }
                    if let Some(meta) = style {
                        let fmt = style_to_format(meta);
                        worksheet.write_formula_with_format(wr, wc, &formula, &fmt)?;
                    } else {
                        worksheet.write_formula(wr, wc, &formula)?;
                    }
                } else if !val.is_empty() {
                    if let Some(meta) = style {
                        let fmt = style_to_format(meta);
                        write_workbook_value(worksheet, wr, wc, val, Some(&fmt))?;
                    } else {
                        write_workbook_value(worksheet, wr, wc, val, None)?;
                    }
                } else if let Some(meta) = style {
                    let fmt = style_to_format(meta);
                    worksheet.write_blank(wr, wc, &fmt)?;
                } else if has_note {
                    worksheet.write_blank(wr, wc, &Format::new())?;
                }
            }
        }

        // Notes.
        for (key, text) in &sheet.notes {
            if text.is_empty() {
                continue;
            }
            if let Some((r, c)) = parse_cell_key(key) {
                if c <= u16::MAX as u32 {
                    let wr = r + row_shift;
                    if wr < 1_048_576 {
                        worksheet.insert_note(
                            wr,
                            c as u16,
                            &Note::new(text.clone()).add_author_prefix(false),
                        )?;
                    }
                }
            }
        }

        write_sheet_validations(worksheet, sheet, row_shift)?;
        write_sheet_conditional_formats(worksheet, sheet)?;

        if sheet.freeze_cols > 0 || sheet.freeze_rows > 0 {
            let fr = sheet.freeze_rows.min(1_048_575);
            let fc = sheet.freeze_cols.min(16_383) as u16;
            worksheet.set_freeze_panes(fr, fc)?;
        }

        if sheet.protected {
            worksheet.protect();
        }

        apply_sheet_page_setup(worksheet, &sheet.page_setup, row_shift)?;
    }
    for named in named_ranges {
        let name = named.name.trim();
        let refers_to = named.refers_to.trim().trim_start_matches('=');
        if name.is_empty() || refers_to.is_empty() || name.starts_with("_xlnm.") {
            continue;
        }
        let adjusted = shift_formula_rows(refers_to, "", &row_shifts);
        let _ = workbook.define_name(name, &adjusted);
    }
    with_atomic_output(path, |temp| {
        workbook.save(temp)?;
        Ok(())
    })
}

fn write_xlsx_sheets(path: &str, sheets: &[SheetData]) -> Result<(), Box<dyn Error + Send + Sync>> {
    write_xlsx_workbook(path, sheets, &[])
}

pub fn save_workbook_sheets(path: &str, sheets: &[SheetData]) -> Result<(), Box<dyn Error + Send + Sync>> {
    let lower = path.to_lowercase();
    if lower.ends_with(".csv") {
        let sheet = sheets.first().ok_or("No sheet to save")?;
        return save_grid(path, &sheet.columns, &sheet.rows);
    }
    if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        return write_xlsx_sheets(path, sheets);
    }
    Err("Unsupported save format. Use .csv, .xlsx, or .xlsm".into())
}

pub fn save_workbook_data(path: &str, data: &WorkbookData) -> Result<(), Box<dyn Error + Send + Sync>> {
    let lower = path.to_lowercase();
    if lower.ends_with(".csv") {
        let sheet = data.sheets.first().ok_or("No sheet to save")?;
        return save_grid(path, &sheet.columns, &sheet.rows);
    }
    if lower.ends_with(".xlsx") || lower.ends_with(".xlsm") {
        return write_xlsx_workbook(path, &data.sheets, &data.named_ranges);
    }
    Err("Unsupported save format. Use .csv, .xlsx, or .xlsm".into())
}

/// Writes arbitrary export bytes (for example a locally generated PDF) with
/// the same atomic replace semantics as workbook saves.
pub fn write_file_atomic(path: &str, bytes: &[u8]) -> Result<(), Box<dyn Error + Send + Sync>> {
    with_atomic_output(path, |temp| {
        std::fs::write(temp, bytes)?;
        Ok(())
    })
}
pub fn save_grid(
    out_path: &str,
    columns: &[String],
    rows: &[Vec<String>],
) -> Result<(), Box<dyn Error + Send + Sync>> {
    let lower = out_path.to_lowercase();
    if lower.ends_with(".csv") {
        let mut out = String::new();
        out.push_str(&columns.iter().map(|c| csv_escape(c)).collect::<Vec<_>>().join(","));
        out.push('\n');
        for row in rows {
            let line = columns
                .iter()
                .enumerate()
                .map(|(i, _)| csv_escape(row.get(i).map(|s| s.as_str()).unwrap_or("")))
                .collect::<Vec<_>>()
                .join(",");
            out.push_str(&line);
            out.push('\n');
        }
        with_atomic_output(out_path, |temp| {
            std::fs::write(temp, out.as_bytes())?;
            Ok(())
        })
    } else if lower.ends_with(".xlsx") {
        let mut workbook = Workbook::new();
        let worksheet = workbook.add_worksheet();
        for (c, name) in columns.iter().enumerate() {
            worksheet.write_string(0, c as u16, name)?;
        }
        for (r, row) in rows.iter().enumerate() {
            let rr = (r + 1) as u32;
            for (c, val) in row.iter().enumerate() {
                if val.is_empty() {
                    continue;
                }
                if let Ok(i) = val.parse::<i64>() {
                    worksheet.write_number(rr, c as u16, i as f64)?;
                } else if let Ok(f) = val.parse::<f64>() {
                    if f.is_finite() {
                        worksheet.write_number(rr, c as u16, f)?;
                    } else {
                        worksheet.write_string(rr, c as u16, val)?;
                    }
                } else if val.eq_ignore_ascii_case("true") {
                    worksheet.write_boolean(rr, c as u16, true)?;
                } else if val.eq_ignore_ascii_case("false") {
                    worksheet.write_boolean(rr, c as u16, false)?;
                } else {
                    worksheet.write_string(rr, c as u16, val)?;
                }
            }
        }
        with_atomic_output(out_path, |temp| {
            workbook.save(temp)?;
            Ok(())
        })
    } else {
        Err("Unsupported save format. Use .csv or .xlsx".into())
    }
}

pub async fn export_query(
    ctx: &SessionContext,
    sql: &str,
    out_path: &str,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    let df = ctx.sql(sql).await?;
    let lower = out_path.to_ascii_lowercase();
    if lower.ends_with(".xlsx") {
        let batches = df.collect().await?;
        return export_batches_to_xlsx(&batches, out_path);
    }
    if !lower.ends_with(".parquet") && !lower.ends_with(".csv") {
        return Err("Unsupported export format. Use .parquet, .csv, or .xlsx".into());
    }
    let temp = temp_output_path(out_path)?;
    let temp_string = temp.to_string_lossy().into_owned();
    let write_result: Result<(), datafusion::error::DataFusionError> = if lower.ends_with(".parquet") {
        df.write_parquet(&temp_string, DataFrameWriteOptions::new(), None)
            .await
            .map(|_| ())
    } else {
        df.write_csv(&temp_string, DataFrameWriteOptions::new(), None)
            .await
            .map(|_| ())
    };
    match write_result {
        Ok(()) => {
            if let Err(error) = replace_output_file(&temp, out_path) {
                let _ = std::fs::remove_file(&temp);
                return Err(error);
            }
            Ok(())
        }
        Err(error) => {
            let _ = std::fs::remove_file(&temp);
            Err(error.into())
        }
    }
}

pub fn export_batches_to_xlsx(
    batches: &[RecordBatch],
    out_path: &str,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    with_atomic_output(out_path, |temp| {
        let mut workbook = Workbook::new();
        let worksheet = workbook.add_worksheet();

        if batches.is_empty() {
            workbook.save(temp)?;
            return Ok(());
        }

        let schema = batches[0].schema();
        for (col_idx, field) in schema.fields().iter().enumerate() {
            worksheet.write(0, col_idx as u16, field.name().as_str())?;
        }

        let mut current_row: u32 = 1;
        for batch in batches {
            for r in 0..batch.num_rows() {
                for c in 0..batch.num_columns() {
                    let col = batch.column(c);
                    if col.is_null(r) {
                        continue;
                    }
                    match col.data_type() {
                        DataType::Int64 => {
                            let arr = col
                                .as_any()
                                .downcast_ref::<arrow::array::Int64Array>()
                                .unwrap();
                            worksheet.write(current_row, c as u16, arr.value(r))?;
                        }
                        DataType::Float64 => {
                            let arr = col
                                .as_any()
                                .downcast_ref::<arrow::array::Float64Array>()
                                .unwrap();
                            worksheet.write(current_row, c as u16, arr.value(r))?;
                        }
                        DataType::Boolean => {
                            let arr = col
                                .as_any()
                                .downcast_ref::<arrow::array::BooleanArray>()
                                .unwrap();
                            worksheet.write(current_row, c as u16, arr.value(r))?;
                        }
                        _ => {
                            let formatter = ArrayFormatter::try_new(
                                col.as_ref(),
                                &FormatOptions::default(),
                            )?;
                            worksheet.write(
                                current_row,
                                c as u16,
                                formatter.value(r).to_string().as_str(),
                            )?;
                        }
                    }
                }
                current_row += 1;
            }
        }

        workbook.save(temp)?;
        Ok(())
    })
}
#[cfg(test)]
mod tests {
    use super::*;
    use std::time::{SystemTime, UNIX_EPOCH};

    fn temp_file(prefix: &str, ext: &str) -> String {
        let nanos = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        let path = std::env::temp_dir().join(format!(
            "sheet_engine_{prefix}_{}_{nanos}.{ext}",
            std::process::id()
        ));
        path.to_string_lossy().into_owned()
    }

    #[test]
    fn xlsx_roundtrip_preserves_values_formulas_and_metadata() {
        let path = temp_file("roundtrip", "xlsx");
        let mut sheet = SheetData {
            name: "Data".to_string(),
            columns: vec!["A", "B", "C", "D"]
                .into_iter()
                .map(String::from)
                .collect(),
            rows: vec![
                vec!["Item", "Qty", "Price", "Total"]
                    .into_iter()
                    .map(String::from)
                    .collect(),
                vec!["Apple", "2", "3.5", "7"]
                    .into_iter()
                    .map(String::from)
                    .collect(),
                vec!["Pear", "4", "2", "8"]
                    .into_iter()
                    .map(String::from)
                    .collect(),
                vec!["Sum", "6", "", "15"]
                    .into_iter()
                    .map(String::from)
                    .collect(),
                vec!["Footer", "", "", ""]
                    .into_iter()
                    .map(String::from)
                    .collect(),
            ],
            row_aligned: true,
            protected: true,
            ..Default::default()
        };
        sheet
            .formulas
            .insert("3_3".to_string(), "=SUM(D2:D3)".to_string());
        sheet.styles.insert(
            "0_0".to_string(),
            SheetCellStyle {
                bold: Some(true),
                align: Some("center".to_string()),
                color: Some("#112233".to_string()),
                bg: Some("#ffeeaa".to_string()),
                wrap: Some(true),
                border: Some(true),
                font_family: Some("Georgia".to_string()),
                font_size: Some(15.0),
                ..Default::default()
            },
        );
        sheet.styles.insert(
            "1_2".to_string(),
            SheetCellStyle {
                num_fmt: Some("currency".to_string()),
                decimals: Some(2),
                ..Default::default()
            },
        );
        sheet.styles.insert(
            "1_1".to_string(),
            SheetCellStyle {
                locked: Some(false),
                ..Default::default()
            },
        );
        sheet.merges.push(MergeRange {
            r1: 4,
            c1: 0,
            r2: 4,
            c2: 1,
        });
        sheet.col_widths.insert("A".to_string(), 140.0);
        sheet.col_widths.insert("C".to_string(), 98.0);
        sheet.row_heights.insert("1".to_string(), 32.0);
        sheet.hidden_cols.push("D".to_string());
        sheet.hidden_rows.push(2);
        sheet
            .notes
            .insert("1_0".to_string(), "Check vendor".to_string());

        let mut second = SheetData {
            name: "Other".to_string(),
            columns: vec!["A".to_string(), "B".to_string()],
            rows: vec![vec!["x".to_string(), "1".to_string()]],
            row_aligned: true,
            ..Default::default()
        };
        second.styles.insert(
            "0_0".to_string(),
            SheetCellStyle {
                italic: Some(true),
                ..Default::default()
            },
        );

        save_workbook_sheets(&path, &[sheet.clone(), second]).expect("save xlsx");
        let loaded = read_workbook_sheets(&path).expect("read xlsx");
        let _ = std::fs::remove_file(&path);

        assert_eq!(loaded.len(), 2);
        let got = &loaded[0];
        assert_eq!(got.name, "Data");
        assert!(got.row_aligned);
        assert_eq!(got.rows[0][0..4], ["Item", "Qty", "Price", "Total"]);
        assert_eq!(got.rows[1][0..4], ["Apple", "2", "3.5", "7"]);
        assert_eq!(got.rows[3][3], "15");
        assert_eq!(got.formulas.get("3_3").map(String::as_str), Some("=SUM(D2:D3)"));
        assert_eq!(got.merges.len(), 1);
        assert_eq!(
            got.merges[0],
            MergeRange {
                r1: 4,
                c1: 0,
                r2: 4,
                c2: 1
            }
        );
        assert_eq!(got.col_widths.get("A"), Some(&140.0));
        assert_eq!(got.col_widths.get("C"), Some(&98.0));
        assert_eq!(got.row_heights.get("1"), Some(&32.0));
        assert_eq!(got.hidden_cols, vec!["D".to_string()]);
        assert_eq!(got.hidden_rows, vec![2]);
        assert_eq!(
            got.notes.get("1_0").map(String::as_str),
            Some("Check vendor")
        );
        assert!(got.protected);
        assert_eq!(
            got.styles.get("1_1").and_then(|s| s.locked),
            Some(false)
        );

        let header_style = got.styles.get("0_0").expect("header style");
        assert_eq!(header_style.bold, Some(true));
        assert_eq!(header_style.align.as_deref(), Some("center"));
        assert_eq!(header_style.wrap, Some(true));
        assert_eq!(header_style.border, Some(true));
        assert_eq!(header_style.font_family.as_deref(), Some("Georgia"));
        assert_eq!(header_style.font_size, Some(15.0));
        assert_eq!(header_style.color.as_deref(), Some("#112233"));
        assert_eq!(header_style.bg.as_deref(), Some("#ffeeaa"));

        let currency = got.styles.get("1_2").expect("currency style");
        assert_eq!(currency.num_fmt.as_deref(), Some("currency"));
        assert_eq!(currency.decimals, Some(2));

        let other = &loaded[1];
        assert_eq!(other.name, "Other");
        assert_eq!(
            other.styles.get("0_0").and_then(|s| s.italic),
            Some(true)
        );
    }

    #[test]
    fn legacy_header_stripped_sheet_roundtrips_and_saves_csv() {
        let xlsx_path = temp_file("legacy", "xlsx");
        let mut legacy = SheetData {
            name: "CSVData".to_string(),
            columns: vec!["Name".to_string(), "Qty".to_string()],
            rows: vec![
                vec!["Apple".to_string(), "3".to_string()],
                vec!["Pear".to_string(), "4".to_string()],
            ],
            row_aligned: false,
            ..Default::default()
        };
        legacy
            .formulas
            .insert("0_1".to_string(), "=2+1".to_string());
        legacy.styles.insert(
            "0_1".to_string(),
            SheetCellStyle {
                italic: Some(true),
                ..Default::default()
            },
        );
        legacy
            .notes
            .insert("0_1".to_string(), "legacy note".to_string());
        legacy.col_widths.insert("B".to_string(), 120.0);
        legacy.row_heights.insert("0".to_string(), 30.0);

        save_workbook_sheets(&xlsx_path, &[legacy.clone()]).expect("save legacy xlsx");
        let loaded = read_workbook_sheets(&xlsx_path).expect("read legacy xlsx");
        let _ = std::fs::remove_file(&xlsx_path);

        let got = &loaded[0];
        assert!(got.row_aligned);
        assert_eq!(got.rows[0][0], "Name");
        assert_eq!(got.rows[0][1], "Qty");
        assert_eq!(got.rows[1][0], "Apple");
        assert_eq!(got.rows[1][1], "3");
        assert_eq!(got.rows[2][0], "Pear");
        assert_eq!(got.formulas.get("1_1").map(String::as_str), Some("=2+1"));
        assert_eq!(got.styles.get("1_1").and_then(|s| s.italic), Some(true));
        assert_eq!(
            got.notes.get("1_1").map(String::as_str),
            Some("legacy note")
        );
        assert_eq!(got.col_widths.get("B"), Some(&120.0));
        assert_eq!(got.row_heights.get("1"), Some(&30.0));

        let csv_path = temp_file("legacy", "csv");
        save_workbook_sheets(&csv_path, &[legacy]).expect("save csv");
        let content = std::fs::read_to_string(&csv_path).expect("read csv");
        let _ = std::fs::remove_file(&csv_path);
        assert_eq!(content, "Name,Qty\nApple,3\nPear,4\n");
    }

    #[test]
    fn xlsx_roundtrip_preserves_validations_and_conditional_formats() {
        let path = temp_file("valcf", "xlsx");
        let mut sheet = SheetData {
            name: "Checks".to_string(),
            columns: vec!["A".to_string(), "B".to_string(), "C".to_string()],
            rows: (0..12)
                .map(|r| vec![format!("item{r}"), r.to_string(), String::new()])
                .collect(),
            row_aligned: true,
            ..Default::default()
        };
        sheet.validations.insert(
            "1_0".to_string(),
            CellValidation {
                kind: "list".to_string(),
                allow_blank: Some(true),
                values: Some(vec!["Apple".to_string(), "Pear".to_string()]),
                min: None,
                max: None,
                message: Some("Pick fruit".to_string()),
            },
        );
        sheet.validations.insert(
            "1_1".to_string(),
            CellValidation {
                kind: "number".to_string(),
                allow_blank: Some(false),
                values: None,
                min: Some(1.0),
                max: Some(10.0),
                message: Some("Between 1 and 10".to_string()),
            },
        );
        sheet.validations.insert(
            "1_2".to_string(),
            CellValidation {
                kind: "text".to_string(),
                allow_blank: Some(false),
                values: None,
                min: Some(2.0),
                max: Some(12.0),
                message: None,
            },
        );
        sheet.cf_rules.push(CfRule {
            id: "a".to_string(),
            op: "gt".to_string(),
            value: "5".to_string(),
            value2: None,
            bg: "#fff2cc".to_string(),
            color: "#7a5a00".to_string(),
            scope: Some("B2:B10".to_string()),
            ..Default::default()
        });
        sheet.cf_rules.push(CfRule {
            id: "b".to_string(),
            op: "between".to_string(),
            value: "10".to_string(),
            value2: Some("20".to_string()),
            bg: "#dff6dd".to_string(),
            color: "#107c41".to_string(),
            scope: Some("C:C".to_string()),
            ..Default::default()
        });
        sheet.cf_rules.push(CfRule {
            id: "c".to_string(),
            op: "contains".to_string(),
            value: "Apple".to_string(),
            value2: None,
            bg: "#fde7e9".to_string(),
            color: "#a4262c".to_string(),
            scope: None,
            ..Default::default()
        });
        sheet.cf_rules.push(CfRule {
            id: "d".to_string(),
            op: "eq".to_string(),
            value: "Apple".to_string(),
            value2: None,
            bg: "#e8f0fe".to_string(),
            color: "#1a3d7c".to_string(),
            scope: Some("A1:A5".to_string()),
            ..Default::default()
        });

        save_workbook_sheets(&path, &[sheet.clone()]).expect("save valcf xlsx");
        let loaded = read_workbook_sheets(&path).expect("read valcf xlsx");
        let _ = std::fs::remove_file(&path);

        let got = &loaded[0];
        assert_eq!(got.validations.len(), 3);
        assert_eq!(
            got.validations.get("1_0"),
            Some(&CellValidation {
                kind: "list".to_string(),
                allow_blank: Some(true),
                values: Some(vec!["Apple".to_string(), "Pear".to_string()]),
                min: None,
                max: None,
                message: Some("Pick fruit".to_string()),
            })
        );
        let num = got.validations.get("1_1").expect("number validation");
        assert_eq!(num.kind, "number");
        assert_eq!(num.allow_blank, Some(false));
        assert_eq!(num.min, Some(1.0));
        assert_eq!(num.max, Some(10.0));
        assert_eq!(num.message.as_deref(), Some("Between 1 and 10"));
        let text = got.validations.get("1_2").expect("text validation");
        assert_eq!(text.kind, "text");
        assert_eq!(text.min, Some(2.0));
        assert_eq!(text.max, Some(12.0));
        assert_eq!(text.allow_blank, Some(false));

        assert_eq!(got.cf_rules.len(), 4);
        let cf0 = &got.cf_rules[0];
        assert_eq!(cf0.op, "gt");
        assert_eq!(cf0.value, "5");
        assert_eq!(cf0.value2, None);
        assert_eq!(cf0.bg, "#fff2cc");
        assert_eq!(cf0.color, "#7a5a00");
        assert_eq!(cf0.scope.as_deref(), Some("B2:B10"));
        assert!(!cf0.id.is_empty());

        let cf1 = &got.cf_rules[1];
        assert_eq!(cf1.op, "between");
        assert_eq!(cf1.value, "10");
        assert_eq!(cf1.value2.as_deref(), Some("20"));
        assert_eq!(cf1.bg, "#dff6dd");
        assert_eq!(cf1.color, "#107c41");
        assert_eq!(cf1.scope.as_deref(), Some("C:C"));

        let cf2 = &got.cf_rules[2];
        assert_eq!(cf2.op, "contains");
        assert_eq!(cf2.value, "Apple");
        assert_eq!(cf2.bg, "#fde7e9");
        assert_eq!(cf2.color, "#a4262c");
        assert_eq!(cf2.scope, None);

        let cf3 = &got.cf_rules[3];
        assert_eq!(cf3.op, "eq");
        assert_eq!(cf3.value, "Apple");
        assert_eq!(cf3.bg, "#e8f0fe");
        assert_eq!(cf3.color, "#1a3d7c");
        assert_eq!(cf3.scope.as_deref(), Some("A1:A5"));
    }

    #[test]
    fn xlsx_roundtrip_preserves_custom_and_builtin_number_formats() {
        let path = temp_file("numfmt", "xlsx");
        let cases: Vec<(&str, Option<u8>, Option<&str>)> = vec![
            ("currency", Some(2), None),
            ("percent", Some(1), None),
            ("comma", Some(2), None),
            ("scientific", Some(2), None),
            ("date", None, None),
            ("time", None, None),
            ("text", None, None),
            ("#,##0.00 \"kg\"", None, Some("#,##0.00 \"kg\"")),
            ("[Red]0.0%", None, Some("[Red]0.0%")),
            ("yyyy-mm-dd", None, Some("yyyy-mm-dd")),
            ("$#,##0.00;[Red]-$#,##0.00", None, Some("$#,##0.00;[Red]-$#,##0.00")),
            ("0.00E+00 \"m\"", None, Some("0.00E+00 \"m\"")),
        ];
        let mut sheet = SheetData {
            name: "Formats".to_string(),
            columns: (0..cases.len())
                .map(|i| format!("C{}", i + 1))
                .collect(),
            rows: vec![vec!["1234.5".to_string(); cases.len()]],
            row_aligned: true,
            ..Default::default()
        };
        for (idx, (num_fmt, decimals, _)) in cases.iter().enumerate() {
            sheet.styles.insert(
                format!("0_{idx}"),
                SheetCellStyle {
                    num_fmt: Some((*num_fmt).to_string()),
                    decimals: *decimals,
                    ..Default::default()
                },
            );
        }
        save_workbook_sheets(&path, &[sheet]).expect("save numfmt xlsx");
        let loaded = read_workbook_sheets(&path).expect("read numfmt xlsx");
        let _ = std::fs::remove_file(&path);
        let got = &loaded[0];
        for (idx, (num_fmt, decimals, expected_custom)) in cases.iter().enumerate() {
            let key = format!("0_{idx}");
            let style = got
                .styles
                .get(&key)
                .unwrap_or_else(|| panic!("missing style for {key} ({num_fmt})"));
            if let Some(expected) = expected_custom {
                assert_eq!(
                    style.num_fmt.as_deref(),
                    Some(*expected),
                    "custom format should round-trip verbatim for {num_fmt}"
                );
            } else {
                assert_eq!(
                    style.num_fmt.as_deref(),
                    Some(*num_fmt),
                    "built-in format should remain classified for {num_fmt}"
                );
                assert_eq!(style.decimals, *decimals);
            }
        }
    }

    #[test]
    fn xlsx_roundtrip_preserves_extended_conditional_formats() {
        let path = temp_file("extcf", "xlsx");
        let expected: Vec<(
            &str,
            &str,
            Option<&str>,
            &str,
            &str,
            &str,
            Option<bool>,
            Option<bool>,
        )> = vec![
            ("gte", "5", None, "#fff2cc", "#7a5a00", "A1:A10", Some(true), None),
            ("lte", "10", None, "#dff6dd", "#107c41", "B1:B10", None, Some(true)),
            (
                "notBetween",
                "2",
                Some("8"),
                "#e8f0fe",
                "#1a3d7c",
                "C1:C10",
                Some(true),
                Some(true),
            ),
            ("notContains", "draft", None, "#fde7e9", "#a4262c", "D1:D10", None, None),
            ("beginsWith", "pre", None, "#fff2cc", "#7a5a00", "E1:E10", None, None),
            ("endsWith", "suf", None, "#dff6dd", "#107c41", "F1:F10", None, None),
            ("blank", "", None, "#e8f0fe", "#1a3d7c", "G1:G10", None, None),
            ("notBlank", "", None, "#fde7e9", "#a4262c", "H1:H10", None, None),
            ("error", "", None, "#fff2cc", "#7a5a00", "I1:I10", None, None),
            ("notError", "", None, "#dff6dd", "#107c41", "J1:J10", None, None),
        ];
        let mut sheet = SheetData {
            name: "CF".to_string(),
            columns: (0..10).map(|i| format!("C{}", i + 1)).collect(),
            rows: vec![vec!["1".to_string(); 10]],
            row_aligned: true,
            ..Default::default()
        };
        for (idx, (op, value, value2, bg, color, scope, bold, italic)) in expected.iter().enumerate() {
            sheet.cf_rules.push(CfRule {
                id: format!("r{idx}"),
                op: (*op).to_string(),
                value: (*value).to_string(),
                value2: value2.map(str::to_string),
                bg: (*bg).to_string(),
                color: (*color).to_string(),
                scope: Some((*scope).to_string()),
                bold: *bold,
                italic: *italic,
            });
        }
        save_workbook_sheets(&path, &[sheet]).expect("save extcf xlsx");
        let loaded = read_workbook_sheets(&path).expect("read extcf xlsx");
        let _ = std::fs::remove_file(&path);
        let got = &loaded[0];
        assert_eq!(got.cf_rules.len(), expected.len());
        for (op, value, value2, bg, color, scope, bold, italic) in expected {
            let rule = got
                .cf_rules
                .iter()
                .find(|r| r.op == op)
                .unwrap_or_else(|| panic!("missing conditional format op {op}"));
            assert_eq!(rule.value, value, "value mismatch for {op}");
            assert_eq!(rule.value2.as_deref(), value2, "value2 mismatch for {op}");
            assert_eq!(rule.bg, bg, "bg mismatch for {op}");
            assert_eq!(rule.color, color, "color mismatch for {op}");
            assert_eq!(rule.scope.as_deref(), Some(scope), "scope mismatch for {op}");
            assert_eq!(rule.bold, bold, "bold mismatch for {op}");
            assert_eq!(rule.italic, italic, "italic mismatch for {op}");
        }
    }

    #[test]
    fn xlsx_roundtrip_preserves_named_ranges_and_freeze_panes() {
        let path = temp_file("namesfreeze", "xlsx");
        let mut first = SheetData {
            name: "Data".to_string(),
            columns: vec!["A".to_string(), "B".to_string()],
            rows: vec![
                vec!["10".to_string(), "20".to_string()],
                vec!["30".to_string(), "40".to_string()],
            ],
            row_aligned: true,
            freeze_cols: 2,
            freeze_rows: 1,
            ..Default::default()
        };
        first
            .formulas
            .insert("1_1".to_string(), "=SUM(Values)".to_string());
        let mut second = SheetData {
            name: "Other".to_string(),
            columns: vec!["A".to_string()],
            rows: vec![vec!["x".to_string()]],
            row_aligned: true,
            freeze_cols: 0,
            freeze_rows: 0,
            ..Default::default()
        };
        second
            .formulas
            .insert("0_0".to_string(), "=Data!A1".to_string());
        let data = WorkbookData {
            sheets: vec![first, second],
            named_ranges: vec![
                NamedRange {
                    name: "Values".to_string(),
                    refers_to: "Data!A1:B2".to_string(),
                },
                NamedRange {
                    name: "FirstCell".to_string(),
                    refers_to: "=Data!$A$1".to_string(),
                },
            ],
        };

        save_workbook_data(&path, &data).expect("save namesfreeze xlsx");
        let got = read_workbook_data(&path).expect("read namesfreeze xlsx");
        let _ = std::fs::remove_file(&path);

        assert_eq!(got.sheets.len(), 2);
        assert_eq!(got.sheets[0].name, "Data");
        assert_eq!(got.sheets[0].freeze_cols, 2);
        assert_eq!(got.sheets[0].freeze_rows, 1);
        assert_eq!(got.sheets[1].name, "Other");
        assert_eq!(got.sheets[1].freeze_cols, 0);
        assert_eq!(got.sheets[1].freeze_rows, 0);

        let mut got_names = got.named_ranges.clone();
        got_names.sort_by(|a, b| a.name.cmp(&b.name));
        assert_eq!(
            got_names,
            vec![
                NamedRange {
                    name: "FirstCell".to_string(),
                    refers_to: "Data!$A$1".to_string(),
                },
                NamedRange {
                    name: "Values".to_string(),
                    refers_to: "Data!A1:B2".to_string(),
                },
            ]
        );
    }

    #[test]
    fn xlsx_roundtrip_preserves_page_setup() {
        let path = temp_file("pagesetup", "xlsx");
        let setup = PageSetup {
            orientation: "landscape".to_string(),
            paper: "Letter".to_string(),
            margins: "wide".to_string(),
            header: "Sales & Co".to_string(),
            footer: "Confidential - page footer".to_string(),
            print_gridlines: true,
            print_headings: true,
            repeat_header_row: true,
            print_area: "A1:C5".to_string(),
            scale: 75,
        };
        let sheet = SheetData {
            name: "Data".to_string(),
            columns: vec!["A".to_string(), "B".to_string(), "C".to_string()],
            rows: (0..5)
                .map(|r| vec![format!("r{r}c1"), format!("r{r}c2"), format!("r{r}c3")])
                .collect(),
            row_aligned: true,
            page_setup: setup.clone(),
            ..Default::default()
        };
        let plain = SheetData {
            name: "Plain".to_string(),
            columns: vec!["A".to_string()],
            rows: vec![vec!["x".to_string()]],
            row_aligned: true,
            ..Default::default()
        };
        save_workbook_sheets(&path, &[sheet, plain]).expect("save pagesetup xlsx");
        let got = read_workbook_sheets(&path).expect("read pagesetup xlsx");
        let _ = std::fs::remove_file(&path);

        assert_eq!(got.len(), 2);
        assert_eq!(got[0].page_setup, setup);
        assert_eq!(got[1].page_setup, PageSetup::default());
    }

    #[test]
    fn legacy_sheet_formula_refs_shift_for_synthetic_header() {
        let path = temp_file("legacyrefs", "xlsx");
        let mut legacy = SheetData {
            name: "CSVData".to_string(),
            columns: vec!["Name".to_string(), "Qty".to_string(), "Total".to_string()],
            rows: vec![
                vec!["Apple".to_string(), "3".to_string(), "6".to_string()],
                vec!["Pear".to_string(), "4".to_string(), "8".to_string()],
            ],
            row_aligned: false,
            ..Default::default()
        };
        legacy
            .formulas
            .insert("0_2".to_string(), "=B1*2".to_string());
        legacy.formulas.insert(
            "1_2".to_string(),
            "=SUM($B$1:B2)+\"A1\"+LOG10(100)+Other!A1+CSVData!B2+SUM(1:1)".to_string(),
        );
        let mut other = SheetData {
            name: "Other".to_string(),
            columns: vec!["A".to_string()],
            rows: vec![vec!["5".to_string()]],
            row_aligned: true,
            ..Default::default()
        };
        other
            .formulas
            .insert("0_0".to_string(), "=CSVData!B1".to_string());
        let data = WorkbookData {
            sheets: vec![legacy, other],
            named_ranges: vec![NamedRange {
                name: "QtyCol".to_string(),
                refers_to: "CSVData!B1:B2".to_string(),
            }],
        };

        save_workbook_data(&path, &data).expect("save legacyrefs xlsx");
        let got = read_workbook_data(&path).expect("read legacyrefs xlsx");
        let _ = std::fs::remove_file(&path);

        let legacy_got = &got.sheets[0];
        assert_eq!(legacy_got.rows[0][0..3], ["Name", "Qty", "Total"]);
        assert_eq!(
            legacy_got.formulas.get("1_2").map(String::as_str),
            Some("=B2*2")
        );
        assert_eq!(
            legacy_got.formulas.get("2_2").map(String::as_str),
            Some("=SUM($B$2:B3)+\"A1\"+LOG10(100)+Other!A1+CSVData!B3+SUM(2:2)")
        );
        let other_got = &got.sheets[1];
        assert_eq!(
            other_got.formulas.get("0_0").map(String::as_str),
            Some("=CSVData!B2")
        );
        assert_eq!(
            got.named_ranges,
            vec![NamedRange {
                name: "QtyCol".to_string(),
                refers_to: "CSVData!B2:B3".to_string(),
            }]
        );
    }

    #[test]
    fn sparse_rows_roundtrip_styles_formulas_merges_and_notes_beyond_lengths() {
        let path = temp_file("sparseroundtrip", "xlsx");
        let mut sheet = SheetData {
            name: "Sparse".to_string(),
            columns: vec!["A", "B", "C", "D", "E", "F"]
                .into_iter()
                .map(String::from)
                .collect(),
            // Intentionally short rows with gaps and trailing cells omitted.
            rows: vec![
                vec!["A1".to_string()],
                vec![],
                vec!["C1".to_string(), "C2".to_string()],
                vec!["D1".to_string()],
                vec![],
                vec!["F1".to_string()],
            ],
            row_aligned: true,
            freeze_cols: 1,
            freeze_rows: 2,
            ..Default::default()
        };
        sheet.styles.insert(
            "0_3".to_string(),
            SheetCellStyle {
                bold: Some(true),
                bg: Some("#fff2cc".to_string()),
                border: Some(true),
                ..Default::default()
            },
        );
        sheet.styles.insert(
            "2_7".to_string(),
            SheetCellStyle {
                italic: Some(true),
                color: Some("#1f4e79".to_string()),
                ..Default::default()
            },
        );
        sheet
            .formulas
            .insert("2_4".to_string(), "=SUM(A1:B2)".to_string());
        sheet
            .formulas
            .insert("5_8".to_string(), "=1+2".to_string());
        sheet.notes.insert(
            "4_5".to_string(),
            "Note beyond the stored row length".to_string(),
        );
        sheet.merges.push(MergeRange {
            r1: 3,
            c1: 2,
            r2: 4,
            c2: 4,
        });
        sheet.col_widths.insert("E".to_string(), 132.0);
        sheet.row_heights.insert("4".to_string(), 28.0);
        sheet.hidden_cols.push("F".to_string());
        sheet.hidden_rows.push(3);

        save_workbook_sheets(&path, &[sheet]).expect("save sparse xlsx");
        let loaded = read_workbook_data(&path).expect("read sparse xlsx");
        let _ = std::fs::remove_file(&path);

        let got = &loaded.sheets[0];
        assert_eq!(got.name, "Sparse");
        assert_eq!(got.rows[0], vec!["A1".to_string()]);
        assert_eq!(got.rows[1], Vec::<String>::new());
        assert_eq!(got.rows[2][0..2], ["C1", "C2"]);
        assert_eq!(got.rows[3][0], "D1");
        assert_eq!(
            got.formulas.get("2_4").map(String::as_str),
            Some("=SUM(A1:B2)")
        );
        assert_eq!(
            got.formulas.get("5_8").map(String::as_str),
            Some("=1+2")
        );
        let style_a = got.styles.get("0_3").expect("sparse style 0_3");
        assert_eq!(style_a.bold, Some(true));
        assert_eq!(style_a.bg.as_deref(), Some("#fff2cc"));
        assert_eq!(style_a.border, Some(true));
        let style_b = got.styles.get("2_7").expect("sparse style 2_7");
        assert_eq!(style_b.italic, Some(true));
        assert_eq!(style_b.color.as_deref(), Some("#1f4e79"));
        assert_eq!(
            got.notes.get("4_5").map(String::as_str),
            Some("Note beyond the stored row length")
        );
        assert_eq!(
            got.merges,
            vec![MergeRange {
                r1: 3,
                c1: 2,
                r2: 4,
                c2: 4,
            }]
        );
        assert_eq!(got.freeze_cols, 1);
        assert_eq!(got.freeze_rows, 2);
        assert_eq!(got.col_widths.get("E"), Some(&132.0));
        assert_eq!(got.row_heights.get("4"), Some(&28.0));
        assert_eq!(got.hidden_cols, vec!["F".to_string()]);
        assert_eq!(got.hidden_rows, vec![3]);
    }

    #[test]
    fn xlsx_roundtrip_preserves_alignment_indent_rotation_shrink_and_side_borders() {
        let path = temp_file("extendedstyle", "xlsx");
        let mut sheet = SheetData {
            name: "Styles".to_string(),
            columns: vec!["A".to_string(), "B".to_string(), "C".to_string(), "D".to_string()],
            rows: vec![
                vec!["Top".to_string(), "Rot".to_string(), "Vert".to_string(), "Box".to_string()],
                vec!["a".to_string(), "b".to_string(), "c".to_string(), "d".to_string()],
            ],
            row_aligned: true,
            ..Default::default()
        };
        sheet.styles.insert(
            "0_0".to_string(),
            SheetCellStyle {
                valign: Some("top".to_string()),
                indent: Some(2),
                rotation: Some(45),
                shrink: Some(true),
                border_top: Some(true),
                ..Default::default()
            },
        );
        sheet.styles.insert(
            "0_1".to_string(),
            SheetCellStyle {
                valign: Some("middle".to_string()),
                rotation: Some(-30),
                ..Default::default()
            },
        );
        sheet.styles.insert(
            "0_2".to_string(),
            SheetCellStyle {
                valign: Some("bottom".to_string()),
                rotation: Some(270),
                ..Default::default()
            },
        );
        sheet.styles.insert(
            "0_3".to_string(),
            SheetCellStyle {
                border: Some(true),
                ..Default::default()
            },
        );

        save_workbook_sheets(&path, &[sheet]).expect("save extended styles xlsx");
        let loaded = read_workbook_sheets(&path).expect("read extended styles xlsx");
        let _ = std::fs::remove_file(&path);
        let got = &loaded[0];

        let top = got.styles.get("0_0").expect("style 0_0");
        assert_eq!(top.valign.as_deref(), Some("top"));
        assert_eq!(top.indent, Some(2));
        assert_eq!(top.rotation, Some(45));
        assert_eq!(top.shrink, Some(true));
        assert_eq!(top.border_top, Some(true));
        assert_ne!(top.border_right, Some(true));
        assert_ne!(top.border_bottom, Some(true));
        assert_ne!(top.border_left, Some(true));

        let rot = got.styles.get("0_1").expect("style 0_1");
        assert_eq!(rot.valign.as_deref(), Some("middle"));
        assert_eq!(rot.rotation, Some(-30));

        let vert = got.styles.get("0_2").expect("style 0_2");
        assert_eq!(vert.valign.as_deref(), Some("bottom"));
        assert_eq!(vert.rotation, Some(270));

        let boxed = got.styles.get("0_3").expect("style 0_3");
        assert_eq!(boxed.border, Some(true));
        assert_eq!(boxed.border_top, Some(true));
        assert_eq!(boxed.border_right, Some(true));
        assert_eq!(boxed.border_bottom, Some(true));
        assert_eq!(boxed.border_left, Some(true));
    }

    #[test]
    fn xlsm_extension_reads_written_workbook() {
        let xlsx_path = temp_file("xlsm_source", "xlsx");
        let xlsm_path = temp_file("xlsm_copy", "xlsm");
        let mut sheet = SheetData {
            name: "MacroSheet".to_string(),
            columns: vec!["A".to_string(), "B".to_string()],
            rows: vec![
                vec!["Item".to_string(), "Qty".to_string()],
                vec!["Apple".to_string(), "2".to_string()],
            ],
            row_aligned: true,
            ..Default::default()
        };
        sheet
            .formulas
            .insert("1_1".to_string(), "=1+1".to_string());
        save_workbook_sheets(&xlsx_path, &[sheet]).expect("save xlsx source");
        std::fs::copy(&xlsx_path, &xlsm_path).expect("copy as xlsm");
        let _ = std::fs::remove_file(&xlsx_path);

        let got = read_workbook_data(&xlsm_path).expect("read xlsm");
        let _ = std::fs::remove_file(&xlsm_path);
        assert_eq!(got.sheets.len(), 1);
        assert_eq!(got.sheets[0].name, "MacroSheet");
        assert_eq!(got.sheets[0].rows[1][0..2], ["Apple", "2"]);
        assert_eq!(
            got.sheets[0].formulas.get("1_1").map(String::as_str),
            Some("=1+1")
        );
    }

    #[test]
    fn compatibility_warnings_cover_unsupported_ooxml_parts() {
        let parts: Vec<String> = [
            "xl/vbaProject.bin",
            "xl/pivotTables/pivotTable1.xml",
            "xl/pivotCache/pivotCacheDefinition1.xml",
            "xl/tables/table1.xml",
            "xl/charts/chart1.xml",
            "xl/drawings/drawing1.xml",
            "xl/drawings/vmlDrawing1.vml",
            "xl/media/image1.png",
            "xl/threadedComments/threadedComment1.xml",
            "xl/externalLinks/externalLink1.xml",
            "xl/slicers/slicer1.xml",
            "xl/activeX/activeX1.xml",
            "xl/richData/rdrichvalue.xml",
        ]
        .into_iter()
        .map(str::to_ascii_lowercase)
        .collect();
        let warnings = compatibility_warnings_for_parts(&parts);
        for expected in [
            "VBA macros",
            "PivotTables",
            "Excel Tables",
            "Embedded charts",
            "Shapes and drawing objects",
            "Embedded images",
            "Threaded comments",
            "External workbook links",
            "Slicers and timelines",
            "Form controls",
            "Rich data types",
        ] {
            assert!(
                warnings.iter().any(|warning| warning.contains(expected)),
                "missing warning containing {expected:?}: {warnings:?}"
            );
        }
        assert_eq!(warnings.len(), 11, "vml comment drawings must not add a shape warning");
    }

    #[test]
    fn compatibility_warnings_ignore_clean_workbook_with_notes() {
        let path = temp_file("clean_warnings", "xlsx");
        let mut sheet = SheetData {
            name: "Notes".to_string(),
            columns: vec!["A".to_string()],
            rows: vec![vec!["hello".to_string()]],
            row_aligned: true,
            ..Default::default()
        };
        sheet.notes.insert("0_0".to_string(), "A supported note".to_string());
        save_workbook_sheets(&path, &[sheet]).expect("save xlsx with note");
        let summary = read_workbook_summary(&path).expect("read workbook summary");
        let _ = std::fs::remove_file(&path);
        assert!(
            summary.compatibility_warnings.is_empty(),
            "unexpected warnings: {:?}",
            summary.compatibility_warnings
        );
        assert_eq!(summary.sheets, vec!["Notes".to_string()]);
    }

    #[test]
    fn xlsm_summary_and_legacy_formats_report_conversion_warnings() {
        let xlsx_path = temp_file("xlsm_summary_src", "xlsx");
        let xlsm_path = temp_file("xlsm_summary_copy", "xlsm");
        let sheet = SheetData {
            name: "Data".to_string(),
            columns: vec!["A".to_string()],
            rows: vec![vec!["1".to_string()]],
            row_aligned: true,
            ..Default::default()
        };
        save_workbook_sheets(&xlsx_path, &[sheet]).expect("save xlsx");
        std::fs::copy(&xlsx_path, &xlsm_path).expect("copy xlsm");
        let _ = std::fs::remove_file(&xlsx_path);

        let summary = read_workbook_summary(&xlsm_path).expect("read xlsm summary");
        let _ = std::fs::remove_file(&xlsm_path);
        assert!(
            summary
                .compatibility_warnings
                .iter()
                .any(|warning| warning.contains("without macros")),
            "expected xlsm macro warning, got {:?}",
            summary.compatibility_warnings
        );

        assert!(legacy_format_warnings("book.xls")
            .iter()
            .any(|warning| warning.contains("Legacy .xls")));
        assert!(legacy_format_warnings("book.ods")
            .iter()
            .any(|warning| warning.contains("OpenDocument")));
        assert!(legacy_format_warnings("book.xlsx").is_empty());
    }

    #[test]
    fn atomic_output_keeps_original_when_write_fails_and_replaces_on_success() {
        let path = temp_file("atomic_output", "txt");
        std::fs::write(&path, b"original").expect("write original");
        let failed: Result<(), Box<dyn Error + Send + Sync>> =
            with_atomic_output(&path, |temp| -> Result<(), Box<dyn Error + Send + Sync>> {
                std::fs::write(temp, b"partial")?;
                Err("simulated failure".into())
            });
        assert!(failed.is_err());
        assert_eq!(std::fs::read_to_string(&path).unwrap(), "original");

        let replaced: Result<(), Box<dyn Error + Send + Sync>> =
            with_atomic_output(&path, |temp| -> Result<(), Box<dyn Error + Send + Sync>> {
                std::fs::write(temp, b"replacement")?;
                Ok(())
            });
        assert!(replaced.is_ok());
        assert_eq!(std::fs::read_to_string(&path).unwrap(), "replacement");
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn write_file_atomic_writes_bytes_and_replaces() {
        let path = temp_file("atomic_bytes", "pdf");
        write_file_atomic(&path, b"first").expect("write first");
        assert_eq!(std::fs::read(&path).unwrap(), b"first");
        write_file_atomic(&path, b"second").expect("write second");
        assert_eq!(std::fs::read(&path).unwrap(), b"second");
        let _ = std::fs::remove_file(&path);
    }
}
