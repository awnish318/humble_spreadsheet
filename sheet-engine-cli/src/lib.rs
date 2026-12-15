use arrow::array::{
    ArrayRef, BooleanBuilder, Float64Builder, Int64Builder, StringBuilder,
};
use arrow::datatypes::{DataType, Field, Schema};
use arrow::ipc::reader::FileReader;
use arrow::record_batch::RecordBatch;
use arrow::util::display::{ArrayFormatter, FormatOptions};
use calamine::{open_workbook_auto, Data, Reader};
use datafusion::dataframe::DataFrameWriteOptions;
use datafusion::datasource::MemTable;
use datafusion::prelude::*;
use rust_xlsxwriter::Workbook;
use serde::Serialize;
use std::error::Error;
use std::fs::File;
use std::sync::Arc;
use std::time::Instant;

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
        || file_path.ends_with(".xls")
        || file_path.ends_with(".ods")
    {
        let batch = xlsx_to_record_batch(file_path)?;
        ctx.register_batch("data", batch)?;
    } else {
        return Err("Unsupported format. Use .parquet, .csv, .arrow, .feather, .xlsx, .xls, or .ods".into());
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

pub async fn export_query(
    ctx: &SessionContext,
    sql: &str,
    out_path: &str,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    let df = ctx.sql(sql).await?;
    if out_path.ends_with(".parquet") {
        df.write_parquet(out_path, DataFrameWriteOptions::new(), None)
            .await?;
    } else if out_path.ends_with(".csv") {
        df.write_csv(out_path, DataFrameWriteOptions::new(), None)
            .await?;
    } else if out_path.ends_with(".xlsx") {
        let batches = df.collect().await?;
        export_batches_to_xlsx(&batches, out_path)?;
    } else {
        return Err("Unsupported export format. Use .parquet, .csv, or .xlsx".into());
    }
    Ok(())
}

pub fn export_batches_to_xlsx(
    batches: &[RecordBatch],
    out_path: &str,
) -> Result<(), Box<dyn Error + Send + Sync>> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();

    if batches.is_empty() {
        workbook.save(out_path)?;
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

    workbook.save(out_path)?;
    Ok(())
}