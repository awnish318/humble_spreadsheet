use datafusion::prelude::SessionContext;
use serde::{Deserialize, Serialize};
use sheet_engine_cli::{
    export_query, query_page, read_workbook_data,
    read_workbook_sheet as read_workbook_sheet_impl,
    read_workbook_summary as read_workbook_summary_impl,
    register_dataset, save_grid, save_workbook_data, DatasetInfo, NamedRange, QueryPageResult,
    SheetData, WorkbookData, WorkbookSummary,
};
use tauri::State;

pub struct EngineState {
    pub ctx: SessionContext,
}

#[derive(Serialize)]
struct OllamaGenerateRequest<'a> {
    model: &'a str,
    prompt: &'a str,
    system: &'a str,
    stream: bool,
}

#[derive(Deserialize)]
struct OllamaGenerateResponse {
    response: String,
}

#[derive(Serialize)]
struct AiAssistantResponse {
    reply: String,
    sql: Option<String>,
}

#[derive(Deserialize)]
struct ChatHistoryItem {
    role: String,
    text: String,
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

#[tauri::command]
async fn read_spreadsheet(path: String) -> Result<QueryPageResult, String> {
    let ctx = SessionContext::new();
    register_dataset(&ctx, &path)
        .await
        .map_err(|e| e.to_string())?;
    query_page(&ctx, "SELECT * FROM data", 0, 200_000)
        .await
        .map_err(|e| e.to_string())
}

#[tauri::command]
async fn save_spreadsheet(path: String, columns: Vec<String>, rows: Vec<Vec<String>>) -> Result<(), String> {
    save_grid(&path, &columns, &rows).map_err(|e| e.to_string())
}

#[tauri::command]
async fn read_workbook(path: String) -> Result<WorkbookData, String> {
    tauri::async_runtime::spawn_blocking(move || read_workbook_data(&path).map_err(|e| e.to_string()))
        .await
        .map_err(|e| e.to_string())?
}

#[tauri::command]
async fn read_workbook_summary(path: String) -> Result<WorkbookSummary, String> {
    tauri::async_runtime::spawn_blocking(move || {
        read_workbook_summary_impl(&path).map_err(|e| e.to_string())
    })
    .await
    .map_err(|e| e.to_string())?
}

#[tauri::command]
async fn read_workbook_sheet(path: String, index: usize) -> Result<SheetData, String> {
    tauri::async_runtime::spawn_blocking(move || {
        read_workbook_sheet_impl(&path, index).map_err(|e| e.to_string())
    })
    .await
    .map_err(|e| e.to_string())?
}

#[tauri::command]
async fn save_workbook(
    path: String,
    sheets: Vec<SheetData>,
    named_ranges: Option<Vec<NamedRange>>,
) -> Result<(), String> {
    let data = WorkbookData {
        sheets,
        named_ranges: named_ranges.unwrap_or_default(),
    };
    tauri::async_runtime::spawn_blocking(move || save_workbook_data(&path, &data).map_err(|e| e.to_string()))
        .await
        .map_err(|e| e.to_string())?
}

#[tauri::command]
async fn ask_ai_assistant(
    prompt: String,
    schema_summary: String,
    model: Option<String>,
    history: Option<Vec<ChatHistoryItem>>,
    context: Option<String>,
) -> Result<AiAssistantResponse, String> {
    let model_name = model.unwrap_or_else(|| "qwen2.5-coder:7b".to_string());

    let system_prompt = "You are a helpful, friendly in-house AI assistant built into Sheet Desktop (an Excel-like spreadsheet app). \
You help the user understand and work with their loaded data. \
You can remember and use the conversation history provided to you. \
The queryable table name is `data` (when a dataset is loaded). \
Rules: \
1. Answer naturally and directly, like a normal chatbot. Use the conversation history for follow-up questions. \
2. If the user asks about the loaded data, columns, rows, categories, values, summaries, filtering, sorting, or calculations, answer using the provided context. \
3. When you need to compute/filter/aggregate from the actual dataset and a dataset is loaded, include ONE valid DataFusion SQL query wrapped inside ```sql ... ``` fences. The query must use table `data`. \
4. If the answer is already clear from the provided context/sample, answer directly without SQL. \
5. Never claim you don't have access to previous messages when history is provided. \
6. Be concise but helpful. \
SQL RULES (important): \
- Always use table name `data`. \
- Always double-quote column identifiers, e.g. \"room name\", \"seating capacity\". This is required for names with spaces/symbols/capitals. \
- Use valid DataFusion/PostgreSQL SQL syntax. \
- For text matching use ILIKE or LOWER(...) when appropriate. \
- Return only one SQL statement inside the ```sql fence.";

    let mut convo = String::new();
    if let Some(items) = history {
        for item in items.iter().rev().take(12).rev() {
            let role = if item.role == "user" { "User" } else { "Assistant" };
            // keep it short
            let t = item.text.chars().take(1200).collect::<String>();
            convo.push_str(&format!("{role}: {t}\n"));
        }
    }

    let ctx = context.unwrap_or_default();
    let full_prompt = format!(
        "Current spreadsheet context:\n{}\n\nDataset schema:\n{}\n\nConversation so far:\n{}\n\nUser message:\n{}",
        if ctx.trim().is_empty() { "No extra context." } else { ctx.trim() },
        if schema_summary.trim().is_empty() { "No dataset schema available." } else { &schema_summary },
        if convo.trim().is_empty() { "(no previous messages)" } else { &convo },
        prompt.trim()
    );

    let client = reqwest::Client::builder()
        .no_proxy()
        .build()
        .map_err(|e| format!("Failed to build HTTP client: {e}"))?;

    let res = client
        .post("http://127.0.0.1:11434/api/generate")
        .json(&OllamaGenerateRequest {
            model: &model_name,
            prompt: &full_prompt,
            system: system_prompt,
            stream: false,
        })
        .send()
        .await
        .map_err(|e| format!("Failed to reach Ollama at http://127.0.0.1:11434: {e}"))?;

    if !res.status().is_success() {
        let status = res.status();
        let body = res.text().await.unwrap_or_default();
        return Err(format!("Ollama returned HTTP {status}: {body}"));
    }

    let parsed: OllamaGenerateResponse = res
        .json()
        .await
        .map_err(|e| format!("Failed to parse Ollama response: {e}"))?;

    let raw = parsed.response.trim().to_string();

    // Extract optional ```sql ... ``` block if the AI decided to write a query
    let extracted_sql = if let Some(start) = raw.find("```sql") {
        let after = &raw[start + 6..];
        after.find("```").map(|end| after[..end].trim().to_string())
    } else {
        None
    };

    Ok(AiAssistantResponse {
        reply: raw,
        sql: extracted_sql,
    })
}

#[tauri::command]
async fn answer_from_result(
    prompt: String,
    sql: String,
    result_preview: String,
    model: Option<String>,
) -> Result<String, String> {
    let model_name = model.unwrap_or_else(|| "qwen2.5-coder:7b".to_string());
    let system_prompt = "You are a helpful in-house spreadsheet assistant inside Sheet Desktop. \
The user asked a question about their loaded dataset. You are given the SQL that was executed and the result. \
Answer the user's question naturally and directly in plain English using the result. \
Be concise and conversational. Do not mention SQL, do not mention queries, do not say you ran anything. Just give the answer.";
    let full_prompt = format!(
        "User question:\n{}\n\nSQL executed (for your reference only, do not mention it):\n{}\n\nResult:\n{}\n\nWrite a natural, direct answer:",
        prompt.trim(),
        sql.trim(),
        result_preview.trim()
    );

    let client = reqwest::Client::builder()
        .no_proxy()
        .build()
        .map_err(|e| format!("Failed to build HTTP client: {e}"))?;

    let res = client
        .post("http://127.0.0.1:11434/api/generate")
        .json(&OllamaGenerateRequest {
            model: &model_name,
            prompt: &full_prompt,
            system: system_prompt,
            stream: false,
        })
        .send()
        .await
        .map_err(|e| format!("Failed to reach Ollama at http://127.0.0.1:11434: {e}"))?;

    if !res.status().is_success() {
        let status = res.status();
        let body = res.text().await.unwrap_or_default();
        return Err(format!("Ollama returned HTTP {status}: {body}"));
    }

    let parsed: OllamaGenerateResponse = res
        .json()
        .await
        .map_err(|e| format!("Failed to parse Ollama response: {e}"))?;
    Ok(parsed.response.trim().to_string())
}

#[tauri::command]
async fn generate_sql_from_prompt(
    prompt: String,
    schema_summary: String,
    model: Option<String>,
) -> Result<String, String> {
    let model_name = model.unwrap_or_else(|| "qwen2.5-coder:7b".to_string());
    let system_prompt = "You are a SQL generator for Apache DataFusion. \
The table name is always `data`. \
Return ONLY a single valid SQL SELECT query with no markdown fences, no ```sql blocks, and no explanation.";

    let full_prompt = format!(
        "Dataset schema:\n{}\n\nUser request:\n{}",
        if schema_summary.trim().is_empty() {
            "Unknown columns (use SELECT * FROM data if unsure)"
        } else {
            &schema_summary
        },
        prompt.trim()
    );

    let client = reqwest::Client::builder()
        .no_proxy()
        .build()
        .map_err(|e| format!("Failed to build HTTP client: {e}"))?;

    let res = client
        .post("[http://127.0.0.1:11434/api/generate](http://127.0.0.1:11434/api/generate)")
        .json(&OllamaGenerateRequest {
            model: &model_name,
            prompt: &full_prompt,
            system: system_prompt,
            stream: false,
        })
        .send()
        .await
        .map_err(|e| format!("Failed to reach Ollama at [http://127.0.0.1:11434](http://127.0.0.1:11434): {e}"))?;

    if !res.status().is_success() {
        let status = res.status();
        let body = res.text().await.unwrap_or_default();
        return Err(format!("Ollama returned HTTP {status}: {body}"));
    }

    let parsed: OllamaGenerateResponse = res
        .json()
        .await
        .map_err(|e| format!("Failed to parse Ollama response: {e}"))?;

    let cleaned = parsed
        .response
        .trim()
        .trim_start_matches("```sql")
        .trim_start_matches("```")
        .trim_end_matches("```")
        .trim()
        .to_string();

    Ok(cleaned)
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
            export_dataset,
            read_spreadsheet,
            save_spreadsheet,
            read_workbook,
            read_workbook_summary,
            read_workbook_sheet,
            save_workbook,
            generate_sql_from_prompt,
            ask_ai_assistant,
            answer_from_result
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}