use datafusion::prelude::SessionContext;
use sheet_engine_cli::{
    export_query, query_page, register_dataset, DatasetInfo, QueryPageResult,
};
use tauri::State;

pub struct EngineState {
    pub ctx: SessionContext,
}

#[tauri::command]
async fn open_dataset(
    state: State<'_, EngineState>,
    path: String,
) -> Result<DatasetInfo, String> {
    register_dataset(&state.ctx, &path)
        .await
        .map_err(|e| e.to_string())
}

#[tauri::command]
async fn run_query_page(
    state: State<'_, EngineState>,
    sql: String,
    offset: usize,
    limit: usize,
) -> Result<QueryPageResult, String> {
    query_page(&state.ctx, &sql, offset, limit)
        .await
        .map_err(|e| e.to_string())
}

#[tauri::command]
async fn export_dataset(
    state: State<'_, EngineState>,
    sql: String,
    out_path: String,
) -> Result<(), String> {
    export_query(&state.ctx, &sql, &out_path)
        .await
        .map_err(|e| e.to_string())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_opener::init())
        .plugin(tauri_plugin_dialog::init())
        .manage(EngineState {
            ctx: SessionContext::new(),
        })
        .invoke_handler(tauri::generate_handler![
            open_dataset,
            run_query_page,
            export_dataset
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}