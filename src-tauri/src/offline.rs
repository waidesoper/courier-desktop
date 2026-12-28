//! Offline mail store: a PST file per Microsoft 365 account.
//!
//! The desktop app syncs Microsoft Graph mail into a local Unicode PST (folders, messages, bodies and
//! attachments). Outlook can open the file, and Courier reads it with the same PST reader it uses for
//! any local file. A small JSON index next to the PST remembers which Graph items are already saved
//! so a sync only appends new mail.

use std::collections::BTreeMap;
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};

use base64::Engine;
use chrono::DateTime;
use pstsmith::{
    UnicodePstAttachment, UnicodePstBatchMessage, UnicodePstImportance, UnicodePstMessage, UnicodePstNamedProperty,
    UnicodePstPropertyName, UnicodePstRecipient, UnicodePstRecipientType, UnicodePstSender, UnicodePstValue,
    UnicodePstWriter, PS_PUBLIC_STRINGS_SET,
};
use serde::{Deserialize, Serialize};

use crate::pst::Mailbox;

// ---------------------------------------------------------------------------------------------
// Paths and the sidecar index.
// ---------------------------------------------------------------------------------------------

/// Folder that holds every offline copy, under Courier's per-user data folder.
pub fn offline_dir(data_dir: &Path) -> PathBuf {
    data_dir.join("offline")
}

fn account_key(account_id: &str) -> String {
    let mut text = String::new();
    for ch in account_id.chars() {
        if ch.is_ascii_alphanumeric() || ch == '-' || ch == '_' {
            text.push(ch.to_ascii_lowercase());
        } else {
            text.push('_');
        }
    }
    if text.len() > 64 {
        text.truncate(64);
    }
    // A short stable suffix keeps two long account ids apart after the cut.
    let mut hash: u32 = 2_166_136_261;
    for byte in account_id.as_bytes() {
        hash ^= u32::from(*byte);
        hash = hash.wrapping_mul(16_777_619);
    }
    if text.is_empty() {
        text.push_str("account");
    }
    format!("{text}-{hash:08x}")
}

/// The PST file that holds one account's offline mail.
pub fn offline_pst_path(data_dir: &Path, account_id: &str) -> PathBuf {
    offline_dir(data_dir).join(format!("{}.pst", account_key(account_id)))
}

fn index_path(pst: &Path) -> PathBuf {
    PathBuf::from(format!("{}.index.json", pst.to_string_lossy()))
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
pub struct OfflineIndex {
    pub version: u32,
    pub account_id: String,
    pub last_sync: Option<String>,
    pub messages: BTreeMap<String, OfflineIndexEntry>,
    pub folders: BTreeMap<String, OfflineFolderEntry>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
pub struct OfflineIndexEntry {
    pub change_key: String,
    pub folder_path: Vec<String>,
    pub synced_at: String,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
pub struct OfflineFolderEntry {
    /// Folder names from the top of the mailbox down, as Graph shows them.
    pub path: Vec<String>,
    /// Graph well-known alias, such as `inbox` or `sentitems`, when the folder has one.
    pub well_known: Option<String>,
}

fn read_index(path: &Path) -> OfflineIndex {
    std::fs::read_to_string(path)
        .ok()
        .and_then(|raw| serde_json::from_str::<OfflineIndex>(&raw).ok())
        .unwrap_or_default()
}

fn write_private_file(path: &Path, bytes: &[u8]) -> Result<(), String> {
    if let Some(parent) = path.parent() {
        std::fs::create_dir_all(parent).map_err(|error| format!("Could not create the offline folder: {error}"))?;
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            let _ = std::fs::set_permissions(parent, std::fs::Permissions::from_mode(0o700));
        }
    }
    std::fs::write(path, bytes).map_err(|error| format!("Could not write {}: {error}", path.display()))?;
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        let _ = std::fs::set_permissions(path, std::fs::Permissions::from_mode(0o600));
    }
    Ok(())
}

fn write_index(path: &Path, index: &OfflineIndex) -> Result<(), String> {
    let text = serde_json::to_string_pretty(index).map_err(|error| error.to_string())?;
    let temporary = path.with_extension("json.tmp");
    write_private_file(&temporary, text.as_bytes())?;
    std::fs::rename(&temporary, path).map_err(|error| format!("Could not save the offline index: {error}"))
}

fn protect_file(path: &Path) {
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        let _ = std::fs::set_permissions(path, std::fs::Permissions::from_mode(0o600));
    }
    #[cfg(not(unix))]
    {
        let _ = path;
    }
}

// ---------------------------------------------------------------------------------------------
// Data coming from the sync code.
// ---------------------------------------------------------------------------------------------

#[derive(Debug, Clone, Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
pub struct OfflineAddress {
    pub name: String,
    pub address: String,
}

#[derive(Debug, Clone, Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
pub struct OfflineAttachmentInput {
    pub name: String,
    pub content_type: String,
    pub content_base64: String,
    pub is_inline: bool,
}

#[derive(Debug, Clone, Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
pub struct OfflineMessageInput {
    /// Microsoft Graph message id. It is never shown; it identifies the item for the index.
    pub graph_id: String,
    pub change_key: String,
    /// Folder path relative to the mailbox root, such as `["Inbox", "Projects"]`.
    pub folder_path: Vec<String>,
    pub subject: String,
    pub from: OfflineAddress,
    pub to: Vec<OfflineAddress>,
    pub cc: Vec<OfflineAddress>,
    pub bcc: Vec<OfflineAddress>,
    pub received_date_time: String,
    pub sent_date_time: Option<String>,
    pub is_read: bool,
    pub is_draft: bool,
    pub importance: String,
    pub categories: Vec<String>,
    pub body_text: String,
    pub body_html: String,
    pub internet_message_id: String,
    pub headers: Option<String>,
    pub attachments: Vec<OfflineAttachmentInput>,
}

// ---------------------------------------------------------------------------------------------
// Results sent back to the window.
// ---------------------------------------------------------------------------------------------

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OfflineSummaryDto {
    pub account_id: String,
    pub path: String,
    pub exists: bool,
    pub size_bytes: u64,
    pub last_sync: Option<String>,
    pub message_count: usize,
    pub folder_count: usize,
}

#[derive(Debug, Clone, Serialize, Default)]
#[serde(rename_all = "camelCase")]
pub struct OfflineEntryDto {
    pub change_key: String,
    pub folder_path: Vec<String>,
    pub synced_at: String,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OfflineStateDto {
    #[serde(flatten)]
    pub summary: OfflineSummaryDto,
    pub messages: BTreeMap<String, OfflineEntryDto>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OfflineAppendResult {
    pub path: String,
    pub appended: usize,
    pub skipped: usize,
}

fn summary_from_index(account_id: &str, pst: &Path, index: &OfflineIndex) -> OfflineSummaryDto {
    let exists = pst.is_file();
    OfflineSummaryDto {
        account_id: account_id.to_string(),
        path: pst.to_string_lossy().to_string(),
        exists,
        size_bytes: if exists {
            std::fs::metadata(pst).map(|meta| meta.len()).unwrap_or(0)
        } else {
            0
        },
        last_sync: index.last_sync.clone(),
        message_count: index.messages.len(),
        folder_count: index.folders.len(),
    }
}

pub fn summary_at(data_dir: &Path, account_id: &str) -> OfflineSummaryDto {
    let pst = offline_pst_path(data_dir, account_id);
    let index = read_index(&index_path(&pst));
    summary_from_index(account_id, &pst, &index)
}

pub fn state_at(data_dir: &Path, account_id: &str) -> OfflineStateDto {
    let pst = offline_pst_path(data_dir, account_id);
    let index = read_index(&index_path(&pst));
    let summary = summary_from_index(account_id, &pst, &index);
    let messages = index
        .messages
        .into_iter()
        .map(|(id, entry)| {
            (
                id,
                OfflineEntryDto {
                    change_key: entry.change_key,
                    folder_path: entry.folder_path,
                    synced_at: entry.synced_at,
                },
            )
        })
        .collect();
    OfflineStateDto { summary, messages }
}

/// Records which Graph folder id belongs to which folder path. The offline reader uses this to
/// answer requests that still carry a Graph folder id.
pub fn set_folders_at(
    data_dir: &Path,
    account_id: &str,
    folders: BTreeMap<String, OfflineFolderEntry>,
) -> Result<(), String> {
    if account_id.trim().is_empty() {
        return Err("Missing the account id.".to_string());
    }
    let pst = offline_pst_path(data_dir, account_id);
    let path = index_path(&pst);
    let mut index = read_index(&path);
    index.version = 1;
    index.account_id = account_id.to_string();
    index.folders = folders;
    write_index(&path, &index)
}

/// Updates the "last synced" time even when a sync found no new mail.
pub fn mark_synced_at(data_dir: &Path, account_id: &str) -> Result<OfflineSummaryDto, String> {
    let pst = offline_pst_path(data_dir, account_id);
    let path = index_path(&pst);
    let mut index = read_index(&path);
    index.version = 1;
    index.account_id = account_id.to_string();
    index.last_sync = Some(now_iso());
    write_index(&path, &index)?;
    Ok(summary_from_index(account_id, &pst, &index))
}

// ---------------------------------------------------------------------------------------------
// Time helpers.
// ---------------------------------------------------------------------------------------------

const WINDOWS_EPOCH_OFFSET_SECONDS: i64 = 11_644_473_600;

fn now_filetime() -> i64 {
    match SystemTime::now().duration_since(UNIX_EPOCH) {
        Ok(elapsed) => {
            (elapsed.as_secs() as i64 + WINDOWS_EPOCH_OFFSET_SECONDS) * 10_000_000
                + i64::from(elapsed.subsec_nanos() / 100)
        }
        Err(_) => 0,
    }
}

fn now_iso() -> String {
    let seconds = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|elapsed| elapsed.as_secs() as i64)
        .unwrap_or(0);
    DateTime::from_timestamp(seconds, 0)
        .map(|value| value.to_rfc3339_opts(chrono::SecondsFormat::Secs, true))
        .unwrap_or_default()
}

fn iso_to_filetime(value: &str) -> Option<i64> {
    DateTime::parse_from_rfc3339(value.trim()).ok().map(|parsed| {
        let utc = parsed.with_timezone(&chrono::Utc);
        let seconds = utc.timestamp() + WINDOWS_EPOCH_OFFSET_SECONDS;
        seconds * 10_000_000 + i64::from(utc.timestamp_subsec_nanos() / 100)
    })
}

// ---------------------------------------------------------------------------------------------
// Writing messages into the PST.
// ---------------------------------------------------------------------------------------------

struct PreparedAttachment {
    name: String,
    mime_type: String,
    data: Vec<u8>,
    hidden: bool,
}

struct PreparedMessage {
    subject: String,
    from: Option<(String, String)>,
    /// name, address, recipient type (1 To, 2 Cc, 3 Bcc)
    recipients: Vec<(String, String, u8)>,
    body_text: String,
    body_html: Option<String>,
    message_id: String,
    search_key: Vec<u8>,
    received: i64,
    submitted: Option<i64>,
    creation: i64,
    modified: i64,
    unsent: bool,
    is_read: bool,
    importance: i32,
    categories: Vec<String>,
    attachments: Vec<PreparedAttachment>,
    graph_id: String,
    headers: Option<String>,
}

fn clean_folder_path(path: &[String]) -> Vec<String> {
    let clean: Vec<String> = path
        .iter()
        .map(|part| part.trim().to_string())
        .filter(|part| !part.is_empty())
        .collect();
    if clean.is_empty() {
        vec!["Inbox".to_string()]
    } else {
        clean
    }
}

fn prepare_message(input: &OfflineMessageInput) -> Result<PreparedMessage, String> {
    let received = iso_to_filetime(&input.received_date_time).unwrap_or_else(now_filetime);
    let submitted = input.sent_date_time.as_deref().and_then(iso_to_filetime);
    let mut recipients: Vec<(String, String, u8)> = Vec::new();
    let mut collect = |list: &[OfflineAddress], kind: u8| {
        for item in list {
            let address = item.address.trim().to_string();
            let name = item.name.trim().to_string();
            if address.is_empty() && name.is_empty() {
                continue;
            }
            recipients.push((name, address, kind));
        }
    };
    collect(&input.to, 1);
    collect(&input.cc, 2);
    collect(&input.bcc, 3);

    let mut attachments: Vec<PreparedAttachment> = Vec::new();
    for item in &input.attachments {
        let bytes = base64::engine::general_purpose::STANDARD
            .decode(item.content_base64.as_bytes())
            .map_err(|error| format!("Could not decode an attachment of “{}”: {error}", input.subject))?;
        let name = if item.name.trim().is_empty() {
            "attachment".to_string()
        } else {
            item.name.clone()
        };
        let mime_type = if item.content_type.trim().is_empty() {
            "application/octet-stream".to_string()
        } else {
            item.content_type.clone()
        };
        attachments.push(PreparedAttachment {
            name,
            mime_type,
            data: bytes,
            hidden: item.is_inline,
        });
    }

    let internet_id = input.internet_message_id.trim().to_string();
    let message_id = if internet_id.is_empty() {
        format!("<{}@courier.offline>", account_key(&input.graph_id))
    } else {
        internet_id
    };
    let from_address = input.from.address.trim();
    let from_name = input.from.name.trim();
    let from = if from_address.is_empty() && from_name.is_empty() {
        None
    } else {
        Some((from_name.to_string(), from_address.to_string()))
    };
    let importance = match input.importance.trim().to_lowercase().as_str() {
        "low" => 0,
        "high" => 2,
        _ => 1,
    };
    let categories: Vec<String> = input
        .categories
        .iter()
        .map(|name| name.trim().trim_start_matches("[").trim_end_matches("]").trim().to_string())
        .filter(|name| !name.is_empty())
        .collect();
    let body_html = {
        let html = input.body_html.trim();
        if html.is_empty() {
            None
        } else {
            Some(input.body_html.clone())
        }
    };
    let subject = input.subject.trim().to_string();
    let body_text = if input.body_text.trim().is_empty() {
        subject.clone()
    } else {
        input.body_text.clone()
    };
    Ok(PreparedMessage {
        subject,
        from,
        recipients,
        body_text,
        body_html,
        message_id,
        search_key: input.graph_id.as_bytes().to_vec(),
        received,
        submitted,
        creation: received,
        modified: now_filetime(),
        unsent: input.is_draft,
        is_read: input.is_read,
        importance,
        categories,
        attachments,
        graph_id: input.graph_id.clone(),
        headers: input.headers.clone(),
    })
}

fn append_prepared(
    writer: &mut UnicodePstWriter,
    folder_path: &[&str],
    prepared: &[PreparedMessage],
) -> Result<(), String> {
    // Every message needs its own attachment, recipient, category and named-property arrays. Build
    // all of them first, so the messages can borrow them without the vectors moving again.
    let owned_categories: Vec<Vec<&str>> = prepared
        .iter()
        .map(|message| message.categories.iter().map(String::as_str).collect())
        .collect();
    let owned_recipients: Vec<Vec<UnicodePstRecipient<'_>>> = prepared
        .iter()
        .map(|message| {
            message
                .recipients
                .iter()
                .map(|(name, email, kind)| UnicodePstRecipient {
                    name,
                    email,
                    recipient_type: match kind {
                        1 => UnicodePstRecipientType::To,
                        2 => UnicodePstRecipientType::Cc,
                        _ => UnicodePstRecipientType::Bcc,
                    },
                    properties: &[],
                })
                .collect()
        })
        .collect();
    let owned_attachments: Vec<Vec<UnicodePstAttachment<'_>>> = prepared
        .iter()
        .map(|message| {
            message
                .attachments
                .iter()
                .map(|item| UnicodePstAttachment {
                    filename: &item.name,
                    mime_type: &item.mime_type,
                    content_id: None,
                    data: &item.data,
                    stream: None,
                    hidden: item.hidden,
                    attached_message: None,
                })
                .collect()
        })
        .collect();
    let owned_named: Vec<[UnicodePstNamedProperty<'_>; 1]> = prepared
        .iter()
        .map(|message| {
            [UnicodePstNamedProperty {
                set: PS_PUBLIC_STRINGS_SET,
                name: UnicodePstPropertyName::Name("CourierGraphId"),
                value: UnicodePstValue::Unicode(&message.graph_id),
            }]
        })
        .collect();

    let messages: Vec<UnicodePstMessage<'_>> = prepared
        .iter()
        .enumerate()
        .map(|(index, message)| UnicodePstMessage {
            message_class: "IPM.Note",
            subject: &message.subject,
            sender: message.from.as_ref().map(|(name, email)| UnicodePstSender {
                name,
                email,
                address_type: "SMTP",
            }),
            recipients: &owned_recipients[index],
            body: &message.body_text,
            html_body: message.body_html.as_deref(),
            message_id: Some(&message.message_id),
            delivery_time: Some(message.received),
            creation_time: message.creation,
            last_modification_time: message.modified,
            unsent: message.unsent,
            properties: &[],
            named_properties: &owned_named[index],
            search_key: Some(&message.search_key),
            is_read: message.is_read,
            importance: match message.importance {
                0 => UnicodePstImportance::Low,
                2 => UnicodePstImportance::High,
                _ => UnicodePstImportance::Normal,
            },
            client_submit_time: message.submitted,
            categories: &owned_categories[index],
            transport_headers: message.headers.as_deref(),
        })
        .collect();

    let batch: Vec<UnicodePstBatchMessage<'_>> = messages
        .iter()
        .enumerate()
        .map(|(index, message)| UnicodePstBatchMessage {
            message: *message,
            attachments: &owned_attachments[index],
        })
        .collect();
    writer
        .append_many_in_folder_with_attachments(folder_path, &batch)
        .map_err(|error| format!("Could not save mail to the offline PST file: {error}"))
}

/// Appends messages that are not in the index yet. Messages already saved are skipped, including
/// messages whose online copy changed later (PST append does not rewrite existing items).
pub fn append_at(
    data_dir: &Path,
    account_id: &str,
    display_name: &str,
    messages: &[OfflineMessageInput],
) -> Result<OfflineAppendResult, String> {
    if account_id.trim().is_empty() {
        return Err("Missing the account id.".to_string());
    }
    let pst = offline_pst_path(data_dir, account_id);
    let index_file = index_path(&pst);
    let mut index = read_index(&index_file);

    let mut fresh: Vec<&OfflineMessageInput> = Vec::new();
    let mut skipped = 0usize;
    for message in messages {
        let graph_id = message.graph_id.trim();
        if graph_id.is_empty() {
            skipped += 1;
            continue;
        }
        if index.messages.contains_key(graph_id) {
            skipped += 1;
            continue;
        }
        fresh.push(message);
    }
    if fresh.is_empty() {
        return Ok(OfflineAppendResult {
            path: pst.to_string_lossy().to_string(),
            appended: 0,
            skipped,
        });
    }

    if let Some(parent) = pst.parent() {
        std::fs::create_dir_all(parent).map_err(|error| format!("Could not create the offline folder: {error}"))?;
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            let _ = std::fs::set_permissions(parent, std::fs::Permissions::from_mode(0o700));
        }
    }

    let existed = pst.is_file();
    let mut writer = if existed {
        UnicodePstWriter::open(&pst).map_err(|error| format!("Could not open the offline PST file: {error}"))?
    } else {
        UnicodePstWriter::create(&pst).map_err(|error| format!("Could not create the offline PST file: {error}"))?
    };
    protect_file(&pst);
    if !existed {
        let store_name = if display_name.trim().is_empty() {
            "Courier offline mail"
        } else {
            display_name.trim()
        };
        writer
            .set_store_display_name(store_name)
            .map_err(|error| format!("Could not name the offline PST file: {error}"))?;
    }

    // Group by folder so one batch adds all new items of a folder in one commit.
    let mut groups: Vec<(Vec<String>, Vec<&OfflineMessageInput>)> = Vec::new();
    for message in fresh {
        let path = clean_folder_path(&message.folder_path);
        if let Some(group) = groups.iter_mut().find(|(existing, _)| *existing == path) {
            group.1.push(message);
        } else {
            groups.push((path, vec![message]));
        }
    }

    let mut appended = 0usize;
    for (folder_path, items) in groups {
        let path_refs: Vec<&str> = folder_path.iter().map(String::as_str).collect();
        let prepared: Vec<PreparedMessage> = items
            .iter()
            .map(|message| prepare_message(message))
            .collect::<Result<_, String>>()?;
        append_prepared(&mut writer, &path_refs, &prepared)?;
        appended += items.len();
        let now = now_iso();
        for message in &items {
            index.messages.insert(
                message.graph_id.clone(),
                OfflineIndexEntry {
                    change_key: message.change_key.clone(),
                    folder_path: folder_path.clone(),
                    synced_at: now.clone(),
                },
            );
        }
        index.version = 1;
        index.account_id = account_id.to_string();
        index.last_sync = Some(now);
        write_index(&index_file, &index)?;
    }
    writer
        .close()
        .map_err(|error| format!("Could not close the offline PST file: {error}"))?;
    protect_file(&pst);
    Ok(OfflineAppendResult {
        path: pst.to_string_lossy().to_string(),
        appended,
        skipped,
    })
}

/// Turns a Graph folder id into the folder id the PST reader uses. Returns `None` when the folder
/// is unknown to the offline copy.
pub fn resolve_folder_at(data_dir: &Path, account_id: &str, graph_folder_id: &str) -> Result<Option<String>, String> {
    let pst = offline_pst_path(data_dir, account_id);
    if !pst.is_file() {
        return Ok(None);
    }
    let index = read_index(&index_path(&pst));
    let Some(entry) = index.folders.get(graph_folder_id) else {
        return Ok(None);
    };
    if entry.path.is_empty() && entry.well_known.is_none() {
        return Ok(None);
    }
    let mailbox = Mailbox::open(&pst)?;
    Ok(mailbox.folder_id_for_path(entry.well_known.as_deref(), &entry.path))
}
