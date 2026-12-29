//! Courier desktop backend: local state, native helpers and the PST/OST mailbox workers.

pub mod offline;
pub mod pst;

use std::collections::HashMap;
use std::io::{Read, Write};
use std::net::TcpListener;
use std::path::{Path, PathBuf};
use std::sync::mpsc::{self, Sender};
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

use base64::Engine;
use serde::{Deserialize, Serialize};
use serde_json::{json, Map, Value};
use tauri::{Manager, State};

use pst::{Mailbox, MessageQuery};

// ---------------------------------------------------------------------------------------------
// Per-mailbox worker. The PST reader uses Rc internally, so each open file lives on one thread.
// ---------------------------------------------------------------------------------------------

enum Job {
    Call {
        method: String,
        payload: Value,
        reply: Sender<Result<Value, String>>,
    },
    Stop,
}

#[derive(Clone)]
struct WorkerHandle {
    tx: Sender<Job>,
}

#[derive(Clone)]
struct AppState {
    mailboxes: Arc<Mutex<HashMap<String, WorkerHandle>>>,
    state: Arc<Mutex<StateFile>>,
    data_dir: PathBuf,
}

struct StateFile {
    path: PathBuf,
    values: Map<String, Value>,
}

fn spawn_worker(path: PathBuf, ready: Sender<Result<(), String>>) -> WorkerHandle {
    let (tx, rx) = mpsc::channel::<Job>();
    std::thread::Builder::new()
        .name("courier-pst".to_string())
        .spawn(move || {
            let mailbox = match Mailbox::open(&path) {
                Ok(mailbox) => {
                    let _ = ready.send(Ok(()));
                    mailbox
                }
                Err(error) => {
                    let _ = ready.send(Err(error));
                    return;
                }
            };
            while let Ok(job) = rx.recv() {
                match job {
                    Job::Stop => break,
                    Job::Call { method, payload, reply } => {
                        let result = dispatch(&mailbox, &method, &payload);
                        let _ = reply.send(result);
                    }
                }
            }
        })
        .expect("could not start the PST/OST reader thread");
    WorkerHandle { tx }
}

fn dispatch(mailbox: &Mailbox, method: &str, payload: &Value) -> Result<Value, String> {
    match method {
        "folders" => json_value(&mailbox.list_folders()),
        "messages" => {
            let query: MessageQuery = if payload.is_null() {
                MessageQuery::default()
            } else {
                serde_json::from_value(payload.clone()).map_err(|error| format!("Invalid message query: {error}"))?
            };
            json_value(&mailbox.list_messages(&query))
        }
        "message" => {
            let id = string_arg(payload, "id")?;
            json_value(&mailbox.get_message(&id)?)
        }
        "headers" => {
            let id = string_arg(payload, "id")?;
            json_value(&mailbox.headers(&id)?)
        }
        "thread" => {
            let id = string_arg(payload, "conversationId")?;
            json_value(&mailbox.thread(&id))
        }
        "recipients" => json_value(&mailbox.recipients()),
        "attachment" => {
            let message_id = string_arg(payload, "messageId")?;
            let attachment_id = string_arg(payload, "attachmentId")?;
            json_value(&mailbox.get_attachment(&message_id, &attachment_id)?)
        }
        "save_attachment" => {
            let message_id = string_arg(payload, "messageId")?;
            let attachment_id = string_arg(payload, "attachmentId")?;
            let path = string_arg(payload, "path")?;
            let saved = mailbox.save_attachment(&message_id, &attachment_id, Path::new(&path))?;
            Ok(Value::String(saved))
        }
        "contacts" => json_value(&mailbox.contacts()),
        "calendars" => json_value(&mailbox.calendars()),
        "events" => {
            let start = payload.get("start").and_then(Value::as_str).unwrap_or("1970-01-01T00:00:00Z");
            let end = payload.get("end").and_then(Value::as_str).unwrap_or("9999-12-31T23:59:59Z");
            json_value(&mailbox.events(start, end))
        }
        "tasks" => json_value(&mailbox.tasks()),
        "task_lists" => json_value(&mailbox.task_lists()),
        "raw_event" => mailbox.raw_event(&string_arg(payload, "id")?),
        "categories" => Ok(json!([])),
        other => Err(format!("The PST/OST reader does not support “{other}”.")),
    }
}

fn json_value<T: Serialize>(value: &T) -> Result<Value, String> {
    serde_json::to_value(value).map_err(|error| error.to_string())
}

fn string_arg(payload: &Value, name: &str) -> Result<String, String> {
    payload
        .get(name)
        .and_then(Value::as_str)
        .map(str::to_string)
        .ok_or_else(|| format!("Missing “{name}”."))
}

fn handle_for(state: &AppState, account: &str) -> Result<WorkerHandle, String> {
    state
        .mailboxes
        .lock()
        .map_err(|_| "Courier’s mailbox list is busy. Try again.".to_string())?
        .get(account)
        .cloned()
        .ok_or_else(|| "This file is not open. Open it again from the top bar.".to_string())
}

fn open_worker(state: &AppState, account: String, path: PathBuf) -> Result<Value, String> {
    if !path.is_file() {
        return Err(format!("The file {} does not exist.", path.display()));
    }
    let kind = path
        .extension()
        .and_then(|value| value.to_str())
        .map(str::to_lowercase)
        .unwrap_or_default();
    if kind != "pst" && kind != "ost" {
        return Err("Courier can open Outlook PST and OST files only.".to_string());
    }
    let name = path
        .file_name()
        .and_then(|value| value.to_str())
        .unwrap_or("Outlook data file")
        .to_string();
    let (ready_tx, ready_rx) = mpsc::channel();
    let handle = spawn_worker(path.clone(), ready_tx);
    match ready_rx.recv_timeout(Duration::from_secs(180)) {
        Ok(Ok(())) => {}
        Ok(Err(error)) => return Err(error),
        Err(_) => return Err("The PST/OST file took too long to open.".to_string()),
    }
    let mut mailboxes = state
        .mailboxes
        .lock()
        .map_err(|_| "Courier’s mailbox list is busy. Try again.".to_string())?;
    if let Some(old) = mailboxes.insert(account.clone(), handle) {
        let _ = old.tx.send(Job::Stop);
    }
    Ok(json!({
        "id": account,
        "name": name,
        "path": path.to_string_lossy(),
        "format": kind,
    }))
}

// ---------------------------------------------------------------------------------------------
// Tauri commands.
// ---------------------------------------------------------------------------------------------

#[tauri::command]
async fn local_open(state: State<'_, AppState>, path: String) -> Result<Value, String> {
    let account = format!("local:{}", uuid::Uuid::new_v4());
    let path = PathBuf::from(path);
    let state = state.inner().clone();
    tauri::async_runtime::spawn_blocking(move || open_worker(&state, account, path))
        .await
        .map_err(|error| error.to_string())?
}

#[derive(Debug, Clone, Deserialize)]
struct RestoreAccount {
    account: String,
    path: String,
}

#[tauri::command]
async fn local_restore(state: State<'_, AppState>, accounts: Vec<RestoreAccount>) -> Result<Value, String> {
    let state = state.inner().clone();
    tauri::async_runtime::spawn_blocking(move || {
        let mut reopened = Vec::new();
        let mut failed = Vec::new();
        for item in accounts {
            let already_open = state
                .mailboxes
                .lock()
                .map(|list| list.contains_key(&item.account))
                .unwrap_or(false);
            if already_open {
                reopened.push(item.account);
                continue;
            }
            match open_worker(&state, item.account.clone(), PathBuf::from(&item.path)) {
                Ok(_) => reopened.push(item.account),
                Err(error) => failed.push(json!({ "account": item.account, "error": error })),
            }
        }
        Ok(json!({ "reopened": reopened, "failed": failed }))
    })
    .await
    .map_err(|error| error.to_string())?
}

#[tauri::command]
fn local_close(state: State<'_, AppState>, account: String) -> Result<(), String> {
    let mut mailboxes = state
        .mailboxes
        .lock()
        .map_err(|_| "Courier’s mailbox list is busy. Try again.".to_string())?;
    if let Some(handle) = mailboxes.remove(&account) {
        let _ = handle.tx.send(Job::Stop);
    }
    Ok(())
}

#[tauri::command]
async fn local_call(
    state: State<'_, AppState>,
    account: String,
    method: String,
    payload: Value,
) -> Result<Value, String> {
    let handle = handle_for(state.inner(), &account)?;
    tauri::async_runtime::spawn_blocking(move || {
        let (reply_tx, reply_rx) = mpsc::channel();
        handle
            .tx
            .send(Job::Call {
                method,
                payload,
                reply: reply_tx,
            })
            .map_err(|_| "The PST/OST reader stopped. Open the file again.".to_string())?;
        reply_rx
            .recv_timeout(Duration::from_secs(600))
            .map_err(|_| "The PST/OST reader did not answer in time.".to_string())?
    })
    .await
    .map_err(|error| error.to_string())?
}

// ---------------------------------------------------------------------------------------------
// Small persisted key/value store for settings, accounts and tokens.
// ---------------------------------------------------------------------------------------------

fn load_state_file(path: &Path) -> Map<String, Value> {
    let Ok(raw) = std::fs::read_to_string(path) else {
        return Map::new();
    };
    match serde_json::from_str::<Value>(&raw) {
        Ok(Value::Object(map)) => map,
        _ => Map::new(),
    }
}

fn write_state_file(file: &StateFile) -> Result<(), String> {
    if let Some(parent) = file.path.parent() {
        std::fs::create_dir_all(parent).map_err(|error| format!("Could not create the settings folder: {error}"))?;
    }
    let text = serde_json::to_string_pretty(&Value::Object(file.values.clone())).map_err(|error| error.to_string())?;
    let temporary = file.path.with_extension("json.tmp");
    std::fs::write(&temporary, text).map_err(|error| format!("Could not save settings: {error}"))?;
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        let _ = std::fs::set_permissions(&temporary, std::fs::Permissions::from_mode(0o600));
    }
    std::fs::rename(&temporary, &file.path).map_err(|error| format!("Could not save settings: {error}"))?;
    Ok(())
}

#[tauri::command]
fn state_get(state: State<'_, AppState>, key: String) -> Result<Option<Value>, String> {
    let file = state
        .state
        .lock()
        .map_err(|_| "Courier’s settings store is busy. Try again.".to_string())?;
    Ok(file.values.get(&key).cloned())
}

#[tauri::command]
fn state_get_all(state: State<'_, AppState>) -> Result<Value, String> {
    let file = state
        .state
        .lock()
        .map_err(|_| "Courier’s settings store is busy. Try again.".to_string())?;
    Ok(Value::Object(file.values.clone()))
}

#[tauri::command]
fn state_set(state: State<'_, AppState>, key: String, value: Value) -> Result<(), String> {
    let mut file = state
        .state
        .lock()
        .map_err(|_| "Courier’s settings store is busy. Try again.".to_string())?;
    if value.is_null() {
        file.values.remove(&key);
    } else {
        file.values.insert(key, value);
    }
    write_state_file(&file)
}

#[tauri::command]
fn state_remove(state: State<'_, AppState>, key: String) -> Result<(), String> {
    let mut file = state
        .state
        .lock()
        .map_err(|_| "Courier’s settings store is busy. Try again.".to_string())?;
    file.values.remove(&key);
    write_state_file(&file)
}

// ---------------------------------------------------------------------------------------------
// Native helpers: file write, external links, OAuth loopback and a small form POST bridge.
// ---------------------------------------------------------------------------------------------

#[tauri::command]
fn write_file(path: String, data: String) -> Result<String, String> {
    let bytes = base64::engine::general_purpose::STANDARD
        .decode(data.as_bytes())
        .map_err(|error| format!("Could not decode the file data: {error}"))?;
    let target = PathBuf::from(&path);
    if let Some(parent) = target.parent() {
        std::fs::create_dir_all(parent).map_err(|error| format!("Could not create the folder: {error}"))?;
    }
    std::fs::write(&target, bytes).map_err(|error| format!("Could not write the file: {error}"))?;
    Ok(path)
}

#[tauri::command]
fn open_external(url: String) -> Result<(), String> {
    let lower = url.to_lowercase();
    if !(lower.starts_with("https://") || lower.starts_with("http://") || lower.starts_with("mailto:")) {
        return Err("Only web and mail links can be opened.".to_string());
    }
    open::that(&url).map_err(|error| format!("Could not open the link: {error}"))
}

const OAUTH_PORT: u16 = 53682;

/// Opens the Microsoft sign-in page in the system browser and waits for the loopback callback.
/// The Entra app must list `http://localhost:53682/callback` as a Mobile and desktop redirect URI.
#[tauri::command]
async fn oauth_authorize(url: String) -> Result<String, String> {
    tauri::async_runtime::spawn_blocking(move || oauth_wait(url))
        .await
        .map_err(|error| error.to_string())?
}

fn oauth_wait(url: String) -> Result<String, String> {
    if !url.starts_with("https://login.microsoftonline.com/") {
        return Err("Courier refused an unexpected sign-in address.".to_string());
    }
    let listener = TcpListener::bind(("127.0.0.1", OAUTH_PORT))
        .map_err(|error| format!("Courier could not listen on localhost:{OAUTH_PORT} for the sign-in reply. Close the other sign-in window and try again. ({error})"))?;
    listener
        .set_nonblocking(true)
        .map_err(|error| format!("Could not start the sign-in listener: {error}"))?;
    open::that(&url).map_err(|error| format!("Could not open the web browser for sign-in: {error}"))?;
    let started = Instant::now();
    while started.elapsed() < Duration::from_secs(300) {
        match listener.accept() {
            Ok((mut stream, _)) => {
                let _ = stream.set_read_timeout(Some(Duration::from_secs(2)));
                let mut buffer = [0u8; 16_384];
                let read = stream.read(&mut buffer).unwrap_or(0);
                let request = String::from_utf8_lossy(&buffer[..read]);
                let path = request
                    .lines()
                    .next()
                    .and_then(|line| line.split_whitespace().nth(1))
                    .unwrap_or("/");
                if path.starts_with("/callback") {
                    let body = "<!doctype html><meta charset=\"utf-8\"><title>Courier sign-in</title><body style=\"font-family:Segoe UI,sans-serif;padding:40px\"><h2>Sign-in finished</h2><p>You can close this tab and return to Courier.</p></body>";
                    let response = format!(
                        "HTTP/1.1 200 OK\r\nContent-Type: text/html; charset=utf-8\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{body}",
                        body.len()
                    );
                    let _ = stream.write_all(response.as_bytes());
                    let _ = stream.flush();
                    return Ok(format!("http://localhost:{OAUTH_PORT}{path}"));
                }
                let response = "HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n";
                let _ = stream.write_all(response.as_bytes());
            }
            Err(error) if error.kind() == std::io::ErrorKind::WouldBlock => {
                std::thread::sleep(Duration::from_millis(80));
            }
            Err(error) => return Err(format!("Sign-in listener failed: {error}")),
        }
    }
    Err("Sign-in timed out. Try again from Settings.".to_string())
}

#[derive(Serialize)]
struct FormResponse {
    status: u16,
    body: String,
}

/// Token-endpoint POST from Rust, so the webview origin never blocks the loopback code exchange.
#[tauri::command]
async fn http_post_form(url: String, body: String) -> Result<FormResponse, String> {
    if !url.starts_with("https://login.microsoftonline.com/") {
        return Err("Courier refused an unexpected token address.".to_string());
    }
    tauri::async_runtime::spawn_blocking(move || {
        let response = ureq::post(&url)
            .set("Content-Type", "application/x-www-form-urlencoded")
            .send_string(&body);
        match response {
            Ok(response) => {
                let status = response.status();
                let body = response.into_string().map_err(|error| error.to_string())?;
                Ok(FormResponse { status, body })
            }
            Err(ureq::Error::Status(status, response)) => {
                let body = response.into_string().unwrap_or_default();
                Ok(FormResponse { status, body })
            }
            Err(error) => Err(format!("Could not reach Microsoft sign-in: {error}")),
        }
    })
    .await
    .map_err(|error| error.to_string())?
}

// ---------------------------------------------------------------------------------------------
// Offline mail: one PST file per Microsoft 365 account.
// ---------------------------------------------------------------------------------------------

#[tauri::command]
fn offline_summary(state: State<'_, AppState>, account_id: String) -> offline::OfflineSummaryDto {
    offline::summary_at(&state.data_dir, &account_id)
}

#[tauri::command]
fn offline_state(state: State<'_, AppState>, account_id: String) -> offline::OfflineStateDto {
    offline::state_at(&state.data_dir, &account_id)
}

#[tauri::command]
fn offline_set_folders(
    state: State<'_, AppState>,
    account_id: String,
    folders: std::collections::BTreeMap<String, offline::OfflineFolderEntry>,
) -> Result<(), String> {
    offline::set_folders_at(&state.data_dir, &account_id, folders)
}

#[tauri::command]
async fn offline_append(
    state: State<'_, AppState>,
    account_id: String,
    display_name: String,
    messages: Vec<offline::OfflineMessageInput>,
) -> Result<offline::OfflineAppendResult, String> {
    let data_dir = state.data_dir.clone();
    tauri::async_runtime::spawn_blocking(move || offline::append_at(&data_dir, &account_id, &display_name, &messages))
        .await
        .map_err(|error| error.to_string())?
}

#[tauri::command]
async fn offline_mark_synced(
    state: State<'_, AppState>,
    account_id: String,
) -> Result<offline::OfflineSummaryDto, String> {
    let data_dir = state.data_dir.clone();
    tauri::async_runtime::spawn_blocking(move || offline::mark_synced_at(&data_dir, &account_id))
        .await
        .map_err(|error| error.to_string())?
}

#[tauri::command]
async fn offline_resolve_folder(
    state: State<'_, AppState>,
    account_id: String,
    graph_folder_id: String,
) -> Result<Option<String>, String> {
    let data_dir = state.data_dir.clone();
    tauri::async_runtime::spawn_blocking(move || offline::resolve_folder_at(&data_dir, &account_id, &graph_folder_id))
        .await
        .map_err(|error| error.to_string())?
}

// ---------------------------------------------------------------------------------------------
// Entry point.
// ---------------------------------------------------------------------------------------------

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_updater::Builder::new().build())
        .plugin(tauri_plugin_process::init())
        .setup(|app| {
            let data_dir = app.path().app_data_dir()?;
            std::fs::create_dir_all(&data_dir)?;
            let state_path = data_dir.join("state.json");
            let values = load_state_file(&state_path);
            app.manage(AppState {
                mailboxes: Arc::new(Mutex::new(HashMap::new())),
                state: Arc::new(Mutex::new(StateFile {
                    path: state_path,
                    values,
                })),
                data_dir,
            });
            // Branded organisation builds set productName; use it for the window title too. The
            // window title comes from the static config, which keeps "Courier" after a merge.
            if let Some(title) = app.config().product_name.clone() {
                if let Some(window) = app.get_webview_window("main") {
                    let _ = window.set_title(&title);
                }
            }
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            local_open,
            local_restore,
            local_close,
            local_call,
            state_get,
            state_get_all,
            state_set,
            state_remove,
            offline_summary,
            offline_state,
            offline_set_folders,
            offline_append,
            offline_mark_synced,
            offline_resolve_folder,
            write_file,
            open_external,
            oauth_authorize,
            http_post_form,
        ])
        .run(tauri::generate_context!())
        .expect("error while running Courier");
}
