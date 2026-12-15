use arrow::util::pretty::pretty_format_batches;
use datafusion::dataframe::DataFrameWriteOptions;
use datafusion::prelude::*;
use sheet_engine_cli::{export_query, register_dataset};
use std::env;
use std::error::Error;
use std::time::Instant;

#[tokio::main]
async fn main() -> Result<(), Box<dyn Error + Send + Sync>> {
    let args: Vec<String> = env::args().collect();
    if args.len() < 3 {
        eprintln!("Usage:");
        eprintln!("  cargo run --release -- --generate <out.parquet> [rows]");
        eprintln!("  cargo run --release -- <in.parquet|in.csv|in.arrow|in.xlsx> \"<SQL>\" [--export <out.parquet|out.csv|out.xlsx>]");
        std::process::exit(1);
    }

    let ctx = SessionContext::new();

    if args[1] == "--generate" {
        let out_path = args.get(2).map(String::as_str).unwrap_or("sample.parquet");
        let row_count: u64 = args
            .get(3)
            .and_then(|s| s.parse().ok())
            .unwrap_or(1_000_000);
        let start = Instant::now();

        let query = format!(
            "SELECT
                value AS id,
                CONCAT('Category_', CAST(value % 10 AS VARCHAR)) AS category,
                CAST((value % 500) + 10.5 AS DOUBLE) AS price
             FROM generate_series(1, {row_count})"
        );

        let df = ctx.sql(&query).await?;
        df.write_parquet(out_path, DataFrameWriteOptions::new(), None)
            .await?;

        println!(
            "Generated {row_count} rows at {out_path} in {:?}",
            start.elapsed()
        );
        return Ok(());
    }

    let file_path = &args[1];
    let sql = &args[2];
    let export_path = args
        .windows(2)
        .find(|w| w[0] == "--export")
        .map(|w| w[1].as_str());

    register_dataset(&ctx, file_path).await?;
    let start = Instant::now();

    if let Some(out) = export_path {
        export_query(&ctx, sql, out).await?;
        println!("Exported query result to {out} in {:?}", start.elapsed());
        return Ok(());
    }

    let batches = ctx.sql(sql).await?.collect().await?;
    let elapsed = start.elapsed();

    let formatted = pretty_format_batches(&batches)?;
    println!("{formatted}");
    println!("Query executed in {:?}", elapsed);

    Ok(())
}