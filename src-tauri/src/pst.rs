//! Read-only Outlook PST/OST reader.
//!
//! Outlook stores mail, appointments, contacts and tasks in one MAPI property database. This module
//! opens a `.pst` or `.ost` file through the pure-Rust `outlook-pst-ost` reader and maps those
//! properties to Courier's data model. It never writes to the file.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use base64::Engine;
use chrono::{DateTime, SecondsFormat, Utc};
use outlook_pst::ltp::prop_context::{GuidValue, PropertyValue};
use outlook_pst::ltp::table_context::{TableContext, TableRowColumnValue};
use outlook_pst::messaging::attachment::{Attachment, AttachmentData, UnicodeAttachment};
use outlook_pst::messaging::folder::Folder as PstFolder;
use outlook_pst::messaging::message::{AnsiMessage, Message as PstMessage, UnicodeMessage};
use outlook_pst::messaging::named_prop::{NamedPropertyGuid, NamedPropertyId};
use outlook_pst::messaging::store::{AnsiStore, EntryId, Store as PstStore, UnicodeStore};
use outlook_pst::ndb::node_id::NodeId;
use outlook_pst::{AnsiPstFile, UnicodePstFile};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};

// ---------------------------------------------------------------------------------------------
// Output model. Field names match the TypeScript types in src/shared/types.ts.
// ---------------------------------------------------------------------------------------------

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct EmailAddress {
    pub name: String,
    pub address: String,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FolderDto {
    pub id: String,
    pub display_name: String,
    pub parent_folder_id: Option<String>,
    pub child_folder_count: u32,
    pub unread_item_count: u32,
    pub total_item_count: u32,
    pub depth: u32,
    pub well_known: Option<String>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MessageSummaryDto {
    pub id: String,
    pub subject: String,
    pub from: EmailAddress,
    pub to_recipients: Vec<EmailAddress>,
    pub received_date_time: String,
    pub is_read: bool,
    pub has_attachments: bool,
    pub importance: String,
    pub body_preview: String,
    pub flagged: bool,
    pub web_link: String,
    pub conversation_id: String,
    pub categories: Vec<String>,
    pub parent_folder_id: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub parent_folder_name: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AttachmentInfoDto {
    pub id: String,
    pub name: String,
    pub content_type: String,
    pub size: u64,
    pub is_inline: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MessageDetailDto {
    #[serde(flatten)]
    pub summary: MessageSummaryDto,
    pub cc_recipients: Vec<EmailAddress>,
    pub bcc_recipients: Vec<EmailAddress>,
    pub sent_date_time: Option<String>,
    pub body_html: String,
    pub internet_message_id: String,
    pub attachments: Vec<AttachmentInfoDto>,
    pub reactions: Vec<Value>,
    pub my_reaction: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MessageListPageDto {
    pub items: Vec<MessageSummaryDto>,
    pub next_link: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MessageHeaderDto {
    pub name: String,
    pub value: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RecipientSuggestionDto {
    pub name: String,
    pub address: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ContactDto {
    pub id: String,
    pub display_name: String,
    pub email_addresses: Vec<EmailAddress>,
    pub company_name: String,
    pub job_title: String,
    pub mobile_phone: String,
    pub business_phones: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CalendarSourceDto {
    pub key: String,
    pub calendar_id: String,
    pub mailbox: String,
    pub name: String,
    pub color: String,
    pub owner: String,
    pub is_default: bool,
    pub can_edit: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AttendeeDto {
    pub name: String,
    pub address: String,
    #[serde(rename = "type")]
    pub kind: String,
    pub response: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CalendarEventDto {
    pub id: String,
    pub subject: String,
    pub start: String,
    pub end: String,
    pub is_all_day: bool,
    pub location: String,
    pub location_address: String,
    pub location_point: Option<Value>,
    pub organizer: String,
    pub show_as: String,
    pub is_online_meeting: bool,
    pub web_link: String,
    pub attendees: Vec<AttendeeDto>,
    pub body_preview: String,
    pub calendar_key: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TaskListDto {
    pub id: String,
    pub display_name: String,
    pub well_known: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TaskDto {
    pub id: String,
    pub list_id: String,
    pub title: String,
    pub status: String,
    pub importance: String,
    pub due: String,
    pub notes: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AttachmentPayloadDto {
    pub name: String,
    pub content_type: String,
    pub content_bytes: String,
    pub size: u64,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AdvancedSearch {
    #[serde(default)]
    pub from: String,
    #[serde(default)]
    pub to: String,
    #[serde(default)]
    pub subject: String,
    #[serde(default)]
    pub body: String,
    #[serde(default)]
    pub received_after: String,
    #[serde(default)]
    pub received_before: String,
    #[serde(default)]
    pub has_attachments: bool,
    #[serde(default)]
    pub folder_id: String,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MessageQuery {
    #[serde(default)]
    pub folder_id: Option<String>,
    #[serde(default)]
    pub search: Option<String>,
    #[serde(default)]
    pub advanced: Option<AdvancedSearch>,
    #[serde(default)]
    pub next_link: Option<String>,
    #[serde(default)]
    pub top: Option<u32>,
}

// ---------------------------------------------------------------------------------------------
// Small conversion helpers.
// ---------------------------------------------------------------------------------------------

type GuidKey = (u32, u16, u16, [u8; 8]);

const fn guid(d1: u32, d2: u16, d3: u16, d4: [u8; 8]) -> GuidKey {
    (d1, d2, d3, d4)
}

const OLE_TAIL: [u8; 8] = [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46];
const PS_MAPI: GuidKey = guid(0x0002_0328, 0, 0, OLE_TAIL);
const PS_PUBLIC_STRINGS: GuidKey = guid(0x0002_0329, 0, 0, OLE_TAIL);
const PSETID_APPOINTMENT: GuidKey = guid(0x0006_2002, 0, 0, OLE_TAIL);
const PSETID_TASK: GuidKey = guid(0x0006_2003, 0, 0, OLE_TAIL);
const PSETID_ADDRESS: GuidKey = guid(0x0006_2004, 0, 0, OLE_TAIL);
#[allow(dead_code)]
const PSETID_COMMON: GuidKey = guid(0x0006_2008, 0, 0, OLE_TAIL);
#[allow(dead_code)]
const PSETID_MEETING: GuidKey = guid(0x6ED8_DA90, 0x450B, 0x101B, [0x98, 0xDA, 0x00, 0xAA, 0x00, 0x3F, 0x13, 0x05]);

fn guid_key(g: &GuidValue) -> GuidKey {
    (g.data1(), g.data2(), g.data3(), *g.data4())
}

#[derive(Default)]
struct NamedProps {
    ids: HashMap<(GuidKey, u32), u16>,
    keywords: Option<u16>,
}

impl NamedProps {
    fn get(&self, set: GuidKey, lid: u32) -> Option<u16> {
        self.ids.get(&(set, lid)).copied()
    }
}

fn text(value: Option<&PropertyValue>) -> String {
    match value {
        Some(PropertyValue::Unicode(v)) => clean(v.to_string()),
        Some(PropertyValue::String8(v)) => clean(v.to_string()),
        Some(PropertyValue::MultipleUnicode(list)) => list
            .iter()
            .map(|v| clean(v.to_string()))
            .filter(|v| !v.is_empty())
            .collect::<Vec<_>>()
            .join("; "),
        Some(PropertyValue::MultipleString8(list)) => list
            .iter()
            .map(|v| clean(v.to_string()))
            .filter(|v| !v.is_empty())
            .collect::<Vec<_>>()
            .join("; "),
        _ => String::new(),
    }
}

fn clean(value: String) -> String {
    value.trim_matches('\0').trim().to_string()
}

fn integer(value: Option<&PropertyValue>) -> Option<i64> {
    match value {
        Some(PropertyValue::Integer16(v)) => Some(i64::from(*v)),
        Some(PropertyValue::Integer32(v)) => Some(i64::from(*v)),
        Some(PropertyValue::Integer64(v)) => Some(*v),
        Some(PropertyValue::Floating32(v)) => Some(*v as i64),
        Some(PropertyValue::Floating64(v)) => Some(*v as i64),
        Some(PropertyValue::Boolean(v)) => Some(i64::from(*v)),
        _ => None,
    }
}

fn boolean(value: Option<&PropertyValue>) -> bool {
    match value {
        Some(PropertyValue::Boolean(v)) => *v,
        Some(PropertyValue::Integer32(v)) => *v != 0,
        Some(PropertyValue::Integer16(v)) => *v != 0,
        Some(PropertyValue::Integer64(v)) => *v != 0,
        _ => false,
    }
}

fn time_value(value: Option<&PropertyValue>) -> Option<i64> {
    match value {
        Some(PropertyValue::Time(v)) => Some(*v),
        Some(PropertyValue::FloatingTime(days)) => {
            let ms = *days * 86_400_000.0;
            Some(ms.round() as i64 * 10_000 + 116_444_736_000_000_000)
        }
        Some(PropertyValue::Integer64(v)) => Some(*v),
        _ => None,
    }
}

fn filetime_to_iso(filetime: i64) -> String {
    if filetime <= 0 {
        return String::new();
    }
    let secs = filetime.div_euclid(10_000_000) - 11_644_473_600;
    DateTime::<Utc>::from_timestamp(secs, 0)
        .map(|value| value.to_rfc3339_opts(SecondsFormat::Secs, true))
        .unwrap_or_default()
}

fn filetime_to_date(filetime: i64) -> String {
    let iso = filetime_to_iso(filetime);
    iso.get(..10).unwrap_or("").to_string()
}

fn html_escape(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    for ch in value.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&#39;"),
            _ => out.push(ch),
        }
    }
    out
}

fn strip_html(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    let mut in_tag = false;
    for ch in value.chars() {
        match ch {
            '<' => {
                in_tag = true;
                out.push(' ');
            }
            '>' => in_tag = false,
            _ if !in_tag => out.push(ch),
            _ => {}
        }
    }
    let decoded = out
        .replace("&nbsp;", " ")
        .replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&#39;", "'");
    decoded.split_whitespace().collect::<Vec<_>>().join(" ")
}

fn preview(value: &str) -> String {
    let flat = value.split_whitespace().collect::<Vec<_>>().join(" ");
    if flat.chars().count() <= 300 {
        flat
    } else {
        let mut short: String = flat.chars().take(300).collect();
        short.push('…');
        short
    }
}

fn entry_hex(entry: &EntryId) -> String {
    let bytes: Vec<u8> = entry.try_into().unwrap_or_default();
    hex_of(&bytes)
}

fn hex_of(bytes: &[u8]) -> String {
    let mut out = String::with_capacity(bytes.len() * 2);
    for byte in bytes {
        use std::fmt::Write as _;
        let _ = write!(&mut out, "{byte:02x}");
    }
    out
}

fn entry_from_hex(id: &str) -> Result<EntryId, String> {
    let bytes = (0..id.len())
        .step_by(2)
        .map(|index| u8::from_str_radix(id.get(index..index + 2).unwrap_or(""), 16))
        .collect::<Result<Vec<_>, _>>()
        .map_err(|_| "That item id is not valid.".to_string())?;
    EntryId::try_from(bytes.as_slice()).map_err(|_| "That item id is not valid.".to_string())
}

fn hex_u32(value: &str) -> Result<u32, String> {
    u32::from_str_radix(value.trim(), 16).map_err(|_| "That attachment id is not valid.".to_string())
}

fn first_text(msg: &dyn PstMessage, ids: &[u16]) -> String {
    for id in ids {
        let value = text(msg.properties().get(*id));
        if !value.is_empty() {
            return value;
        }
    }
    String::new()
}

fn named_text(msg: &dyn PstMessage, named: &NamedProps, set: GuidKey, lid: u32) -> String {
    named
        .get(set, lid)
        .map(|id| text(msg.properties().get(id)))
        .unwrap_or_default()
}

fn named_time(msg: &dyn PstMessage, named: &NamedProps, set: GuidKey, lid: u32, fallback: u16) -> Option<i64> {
    named
        .get(set, lid)
        .and_then(|id| time_value(msg.properties().get(id)))
        .or_else(|| time_value(msg.properties().get(fallback)))
}

fn named_integer(msg: &dyn PstMessage, named: &NamedProps, set: GuidKey, lid: u32) -> Option<i64> {
    named
        .get(set, lid)
        .and_then(|id| integer(msg.properties().get(id)))
}

fn named_bool(msg: &dyn PstMessage, named: &NamedProps, set: GuidKey, lid: u32) -> bool {
    named
        .get(set, lid)
        .map(|id| boolean(msg.properties().get(id)))
        .unwrap_or(false)
}

fn categories_of(msg: &dyn PstMessage, named: &NamedProps) -> Vec<String> {
    let Some(id) = named.keywords else {
        return Vec::new();
    };
    let raw = msg.properties().get(id);
    let mut out: Vec<String> = Vec::new();
    let add = |value: &str, out: &mut Vec<String>| {
        for part in value.split(';') {
            let name = part.trim();
            if !name.is_empty() && !out.iter().any(|item| item == name) {
                out.push(name.to_string());
            }
        }
    };
    match raw {
        Some(PropertyValue::MultipleUnicode(list)) => {
            for value in list {
                add(&value.to_string(), &mut out);
            }
        }
        Some(PropertyValue::MultipleString8(list)) => {
            for value in list {
                add(&value.to_string(), &mut out);
            }
        }
        Some(PropertyValue::Unicode(value)) => add(&value.to_string(), &mut out),
        Some(PropertyValue::String8(value)) => add(&value.to_string(), &mut out),
        _ => {}
    }
    out
}

#[allow(dead_code)]
fn weekday_name(day: u8) -> &'static str {
    match day {
        0 => "MO",
        1 => "TU",
        2 => "WE",
        3 => "TH",
        4 => "FR",
        5 => "SA",
        _ => "SU",
    }
}

// ---------------------------------------------------------------------------------------------
// PST/OST backend.
// ---------------------------------------------------------------------------------------------

enum Backend {
    Unicode(Rc<UnicodeStore>),
    Ansi(Rc<AnsiStore>),
}

impl Backend {
    fn store(&self) -> Rc<dyn PstStore> {
        match self {
            Self::Unicode(store) => store.clone(),
            Self::Ansi(store) => store.clone(),
        }
    }

    fn ipm_root(&self) -> Result<EntryId, String> {
        self.store()
            .properties()
            .ipm_sub_tree_entry_id()
            .map_err(|error| format!("This file has no mailbox folder tree: {error}"))
    }

    fn make_entry(&self, node: NodeId) -> Result<EntryId, String> {
        self.store()
            .properties()
            .make_entry_id(node)
            .map_err(|error| format!("Could not read the item id: {error}"))
    }

    fn open_folder(&self, entry: &EntryId) -> Result<Rc<dyn PstFolder>, String> {
        self.store()
            .open_folder(entry)
            .map_err(|error| format!("Could not read a folder: {error}"))
    }

    fn open_message(&self, entry: &EntryId) -> Result<Rc<dyn PstMessage>, String> {
        self.store()
            .open_message(entry, None)
            .map_err(|error| format!("Could not read a message: {error}"))
    }

    fn attachment_bytes(&self, message: &EntryId, node: NodeId) -> Result<Vec<u8>, String> {
        fn binary(data: Option<&AttachmentData>) -> Option<Vec<u8>> {
            match data {
                Some(AttachmentData::Binary(value)) => Some(value.buffer().to_vec()),
                _ => None,
            }
        }
        match self {
            Self::Unicode(store) => {
                let message =
                    UnicodeMessage::read(store.clone(), message, None).map_err(|error| error.to_string())?;
                let attachment = UnicodeAttachment::read(message, node, None).map_err(|error| error.to_string())?;
                binary(attachment.data()).ok_or_else(|| "This attachment has no file content.".to_string())
            }
            Self::Ansi(store) => {
                let message = AnsiMessage::read(store.clone(), message, None).map_err(|error| error.to_string())?;
                let attachment = outlook_pst::messaging::attachment::AnsiAttachment::read(message, node, None)
                    .map_err(|error| error.to_string())?;
                binary(attachment.data()).ok_or_else(|| "This attachment has no file content.".to_string())
            }
        }
    }
}

#[derive(Clone)]
struct FolderRec {
    id: String,
    entry: EntryId,
    name: String,
    depth: u32,
    parent_id: Option<String>,
    child_count: u32,
    unread: u32,
    total: u32,
    well_known: Option<String>,
    mail: bool,
}

pub struct Mailbox {
    backend: Backend,
    named: NamedProps,
    folders: Vec<FolderRec>,
    folder_index: HashMap<String, usize>,
    mail_folder_ids: Vec<String>,
    summaries: RefCell<HashMap<String, MessageSummaryDto>>,
    item_folders: RefCell<HashMap<String, (String, String)>>,
}

impl Mailbox {
    pub fn open(path: &std::path::Path) -> Result<Self, String> {
        let backend = match UnicodePstFile::open(path) {
            Ok(file) => Backend::Unicode(
                UnicodeStore::read(Rc::new(file)).map_err(|error| format!("Could not read this PST/OST file: {error}"))?,
            ),
            Err(_) => {
                let file = AnsiPstFile::open(path)
                    .map_err(|error| format!("Could not read this PST/OST file. It may be damaged, password-protected, or not an Outlook data file. ({error})"))?;
                Backend::Ansi(
                    AnsiStore::read(Rc::new(file)).map_err(|error| format!("Could not read this PST/OST file: {error}"))?,
                )
            }
        };
        let named = build_named_props(&backend);
        let mut mailbox = Self {
            backend,
            named,
            folders: Vec::new(),
            folder_index: HashMap::new(),
            mail_folder_ids: Vec::new(),
            summaries: RefCell::new(HashMap::new()),
            item_folders: RefCell::new(HashMap::new()),
        };
        mailbox.index_folders()?;
        Ok(mailbox)
    }

    fn index_folders(&mut self) -> Result<(), String> {
        let root_entry = self.backend.ipm_root()?;
        let root = self.backend.open_folder(&root_entry)?;
        let mut records: Vec<FolderRec> = Vec::new();
        let mut used_well_known: HashSet<String> = HashSet::new();
        self.walk_folders(&root, 0, None, &mut records, &mut used_well_known);
        for (index, folder) in records.iter().enumerate() {
            self.folder_index.insert(folder.id.clone(), index);
        }
        self.mail_folder_ids = records.iter().filter(|folder| folder.mail).map(|folder| folder.id.clone()).collect();
        self.folders = records;
        Ok(())
    }

    fn walk_folders(
        &self,
        folder: &Rc<dyn PstFolder>,
        depth: u32,
        parent_id: Option<&str>,
        out: &mut Vec<FolderRec>,
        used_well_known: &mut HashSet<String>,
    ) {
        let Some(table) = folder.hierarchy_table() else {
            return;
        };
        let row_nodes: Vec<NodeId> = table.rows_matrix().map(|row| NodeId::from(u32::from(row.id()))).collect();
        for node in row_nodes {
            let Ok(entry) = self.backend.make_entry(node) else {
                continue;
            };
            let Ok(child) = self.backend.open_folder(&entry) else {
                continue;
            };
            let name = child.properties().display_name().unwrap_or_else(|_| "Folder".to_string());
            let entry_id = entry_hex(&entry);
            let well_known = if depth == 0 { well_known_folder(&name) } else { None };
            let id = match well_known {
                Some(key) if used_well_known.insert(key.to_string()) => key.to_string(),
                _ => entry_id,
            };
            let key = well_known.map(str::to_string);
            let mail = !(depth == 0 && is_non_mail_folder(&name));
            let total = child.properties().content_count().unwrap_or(0).max(0) as u32;
            let unread = child.properties().unread_count().unwrap_or(0).max(0) as u32;
            let child_count = child.properties().has_sub_folders().unwrap_or(false) as u32;
            let record = FolderRec {
                id: id.clone(),
                entry,
                name,
                depth,
                parent_id: parent_id.map(str::to_string),
                child_count,
                unread,
                total,
                well_known: if id == key.clone().unwrap_or_default() { key } else { None },
                mail,
            };
            out.push(record);
            self.walk_folders(&child, depth + 1, Some(&id), out, used_well_known);
        }
    }

    fn resolve_folder(&self, folder_id: &str) -> Option<&FolderRec> {
        if folder_id.is_empty() {
            return None;
        }
        if let Some(index) = self.folder_index.get(folder_id) {
            return self.folders.get(*index);
        }
        None
    }

    fn default_mail_folder(&self) -> Option<&FolderRec> {
        self.folder_index
            .get("inbox")
            .and_then(|index| self.folders.get(*index))
            .filter(|folder| folder.mail)
            .or_else(|| self.mail_folder_ids.first().and_then(|id| self.resolve_folder(id)))
    }

    fn folder_dto(&self, folder: &FolderRec) -> FolderDto {
        FolderDto {
            id: folder.id.clone(),
            display_name: folder.name.clone(),
            parent_folder_id: folder.parent_id.clone(),
            child_folder_count: folder.child_count,
            unread_item_count: folder.unread,
            total_item_count: folder.total,
            depth: folder.depth,
            well_known: folder.well_known.clone(),
        }
    }

    pub fn list_folders(&self) -> Vec<FolderDto> {
        self.folders
            .iter()
            .filter(|folder| folder.mail)
            .map(|folder| self.folder_dto(folder))
            .collect()
    }

    /// Finds a mail folder by its well-known alias or by the folder names from the top down (case
    /// does not matter). Offline copies use this to map a Graph folder id to a PST folder id.
    pub fn folder_id_for_path(&self, well_known: Option<&str>, path: &[String]) -> Option<String> {
        if let Some(key) = well_known {
            if let Some(folder) = self
                .folders
                .iter()
                .find(|folder| folder.mail && folder.well_known.as_deref() == Some(key))
            {
                return Some(folder.id.clone());
            }
        }
        let wanted: Vec<String> = path
            .iter()
            .map(|part| part.trim().to_lowercase())
            .filter(|part| !part.is_empty())
            .collect();
        if wanted.is_empty() {
            return None;
        }
        for folder in self.folders.iter().filter(|folder| folder.mail) {
            let mut names = vec![folder.name.trim().to_lowercase()];
            let mut parent = folder.parent_id.as_deref();
            let mut guard = 0;
            while let Some(parent_id) = parent {
                let Some(parent_folder) = self.resolve_folder(parent_id) else {
                    break;
                };
                names.push(parent_folder.name.trim().to_lowercase());
                parent = parent_folder.parent_id.as_deref();
                guard += 1;
                if guard > 32 {
                    break;
                }
            }
            names.reverse();
            if names == wanted {
                return Some(folder.id.clone());
            }
        }
        None
    }

    fn summary_for(
        &self,
        message: &Rc<dyn PstMessage>,
        entry: &EntryId,
        folder_id: &str,
        folder_name: Option<&str>,
    ) -> MessageSummaryDto {
        let id = entry_hex(entry);
        if let Some(cached) = self.summaries.borrow().get(&id) {
            return cached.clone();
        }
        let subject = first_text(message.as_ref(), &[0x0037, 0x0E1D]);
        let subject = if subject.is_empty() { "(no subject)".to_string() } else { subject };
        let (to_recipients, _, _) = recipients_of(message.as_ref());
        let plain = body_plain(message.as_ref());
        let received = time_value(message.properties().get(0x0E06))
            .or_else(|| time_value(message.properties().get(0x0039)))
            .or_else(|| time_value(message.properties().get(0x3008)))
            .or_else(|| time_value(message.properties().get(0x3007)))
            .unwrap_or(0);
        let flags = integer(message.properties().get(0x0E07)).unwrap_or(0);
        let has_attachments = message.attachment_table().is_some() || flags & 0x0010 != 0;
        let importance = match integer(message.properties().get(0x0017)).unwrap_or(1) {
            0 => "low",
            2 => "high",
            _ => "normal",
        };
        let flagged = integer(message.properties().get(0x0E17)).unwrap_or(0) & 0x0002 != 0
            || named_time(message.as_ref(), &self.named, PSETID_TASK, 0x8105, 0xFFFF).is_some();
        let conversation = first_text(message.as_ref(), &[0x0071, 0x0070]);
        let conversation_id = if conversation.is_empty() {
            normalize_subject(&subject)
        } else {
            conversation
        };
        let summary = MessageSummaryDto {
            id,
            subject,
            from: sender_of(message.as_ref()),
            to_recipients,
            received_date_time: filetime_to_iso(received),
            is_read: flags & 0x0001 != 0,
            has_attachments,
            importance: importance.to_string(),
            body_preview: preview(&plain),
            flagged,
            web_link: String::new(),
            conversation_id,
            categories: categories_of(message.as_ref(), &self.named),
            parent_folder_id: folder_id.to_string(),
            parent_folder_name: folder_name.map(str::to_string),
        };
        self.summaries.borrow_mut().insert(summary.id.clone(), summary.clone());
        self.item_folders
            .borrow_mut()
            .insert(summary.id.clone(), (folder_id.to_string(), folder_name.unwrap_or("").to_string()));
        summary
    }

        #[allow(dead_code)]
    fn open_summary(
        &self, message_id: &str, folder_id: &str, folder_name: Option<&str>) -> Result<MessageSummaryDto, String> {
        let entry = entry_from_hex(message_id)?;
        let message = self.backend.open_message(&entry)?;
        Ok(self.summary_for(&message, &entry, folder_id, folder_name))
    }

    fn folder_context_for(&self, message_id: &str) -> (String, Option<String>) {
        match self.item_folders.borrow().get(message_id) {
            Some((id, name)) if !name.is_empty() => (id.clone(), Some(name.clone())),
            Some((id, _)) => (id.clone(), None),
            None => (String::new(), None),
        }
    }

    pub fn list_messages(&self, query: &MessageQuery) -> MessageListPageDto {
        let searching_text = query.search.as_deref().unwrap_or("").trim().to_lowercase();
        let searching = !searching_text.is_empty() || query.advanced.as_ref().is_some_and(|a| {
            !a.from.trim().is_empty()
                || !a.to.trim().is_empty()
                || !a.subject.trim().is_empty()
                || !a.body.trim().is_empty()
                || !a.received_after.trim().is_empty()
                || !a.received_before.trim().is_empty()
                || a.has_attachments
        });
        let folder_ids: Vec<String> = match query.folder_id.as_deref().filter(|id| !id.is_empty()) {
            Some(id) => self
                .resolve_folder(id)
                .map(|folder| vec![folder.id.clone()])
                .unwrap_or_default(),
            None if searching => self.mail_folder_ids.clone(),
            None => self
                .default_mail_folder()
                .map(|folder| vec![folder.id.clone()])
                .unwrap_or_default(),
        };
        let advanced = query.advanced.clone().unwrap_or_default();
        let mut items: Vec<MessageSummaryDto> = Vec::new();
        for folder_id in folder_ids {
            let Some(folder) = self.resolve_folder(&folder_id) else {
                continue;
            };
            let Ok(opened) = self.backend.open_folder(&folder.entry) else {
                continue;
            };
            let Some(contents) = opened.contents_table() else {
                continue;
            };
            let nodes: Vec<NodeId> = contents.rows_matrix().map(|row| NodeId::from(u32::from(row.id()))).collect();
            for node in nodes {
                let Ok(entry) = self.backend.make_entry(node) else {
                    continue;
                };
                let Ok(message) = self.backend.open_message(&entry) else {
                    continue;
                };
                let class = message.properties().message_class().unwrap_or_default();
                if !is_mail_class(&class) {
                    continue;
                }
                let summary = self.summary_for(&message, &entry, &folder.id, Some(&folder.name));
                if !self.matches(&summary, &message, &searching_text, &advanced) {
                    continue;
                }
                items.push(summary);
            }
        }
        items.sort_by(|a, b| b.received_date_time.cmp(&a.received_date_time));
        MessageListPageDto { items, next_link: None }
    }

    fn matches(&self, summary: &MessageSummaryDto, message: &Rc<dyn PstMessage>, text_query: &str, advanced: &AdvancedSearch) -> bool {
        let haystack = format!(
            "{} {} {} {}",
            summary.subject,
            summary.from.name,
            summary.from.address,
            summary
                .to_recipients
                .iter()
                .map(|item| format!("{} {}", item.name, item.address))
                .collect::<Vec<_>>()
                .join(" ")
        )
        .to_lowercase();
        let body_plain = if text_query.is_empty() && advanced.body.trim().is_empty() {
            String::new()
        } else {
            body_plain(message.as_ref()).to_lowercase()
        };
        if !text_query.is_empty() {
            let body_hit = body_plain.contains(text_query);
            if !haystack.contains(text_query) && !summary.body_preview.to_lowercase().contains(text_query) && !body_hit {
                return false;
            }
        }
        let check = |needle: &str, hay: &str| needle.trim().is_empty() || hay.to_lowercase().contains(&needle.trim().to_lowercase());
        if !check(&advanced.from, &format!("{} {}", summary.from.name, summary.from.address)) {
            return false;
        }
        if !check(&advanced.to, &summary.to_recipients.iter().map(|item| format!("{} {}", item.name, item.address)).collect::<Vec<_>>().join(" ")) {
            return false;
        }
        if !check(&advanced.subject, &summary.subject) {
            return false;
        }
        if !check(&advanced.body, &body_plain) {
            return false;
        }
        if advanced.has_attachments && !summary.has_attachments {
            return false;
        }
        let day = summary.received_date_time.get(..10).unwrap_or("");
        if !advanced.received_after.trim().is_empty() && day < advanced.received_after.trim() {
            return false;
        }
        if !advanced.received_before.trim().is_empty() && day > advanced.received_before.trim() {
            return false;
        }
        true
    }

    pub fn get_message(&self, message_id: &str) -> Result<MessageDetailDto, String> {
        let entry = entry_from_hex(message_id)?;
        let message = self.backend.open_message(&entry)?;
        let (folder_id, folder_name) = self.folder_context_for(message_id);
        let summary = self.summary_for(&message, &entry, &folder_id, folder_name.as_deref());
        let (_, cc, bcc) = recipients_of(message.as_ref());
        let sent = time_value(message.properties().get(0x0039)).or_else(|| time_value(message.properties().get(0x0E06)));
        let internet_message_id = first_text(message.as_ref(), &[0x1035]);
        let attachments = attachments_of(message.as_ref());
        Ok(MessageDetailDto {
            summary,
            cc_recipients: cc,
            bcc_recipients: bcc,
            sent_date_time: sent.map(filetime_to_iso).filter(|value| !value.is_empty()),
            body_html: body_html(message.as_ref()),
            internet_message_id,
            attachments,
            reactions: Vec::new(),
            my_reaction: String::new(),
        })
    }

    pub fn headers(&self, message_id: &str) -> Result<Vec<MessageHeaderDto>, String> {
        let entry = entry_from_hex(message_id)?;
        let message = self.backend.open_message(&entry)?;
        let raw = first_text(message.as_ref(), &[0x007D]);
        let mut headers: Vec<MessageHeaderDto> = Vec::new();
        for line in raw.lines() {
            if line.starts_with(' ') || line.starts_with('\t') {
                if let Some(last) = headers.last_mut() {
                    last.value.push(' ');
                    last.value.push_str(line.trim());
                }
                continue;
            }
            if let Some((name, value)) = line.split_once(':') {
                headers.push(MessageHeaderDto {
                    name: name.trim().to_string(),
                    value: value.trim().to_string(),
                });
            }
        }
        Ok(headers)
    }

    pub fn thread(&self, conversation_id: &str) -> Vec<MessageSummaryDto> {
        let query = MessageQuery {
            folder_id: None,
            search: None,
            advanced: None,
            next_link: None,
            top: None,
        };
        let mut items = self.list_messages(&query).items;
        items.retain(|item| item.conversation_id == conversation_id);
        items.sort_by(|a, b| a.received_date_time.cmp(&b.received_date_time));
        items
    }

    pub fn recipients(&self) -> Vec<RecipientSuggestionDto> {
        let mut seen: HashSet<String> = HashSet::new();
        let mut out: Vec<RecipientSuggestionDto> = Vec::new();
        let mut add = |name: String, address: String| {
            let key = address.trim().to_lowercase();
            if key.is_empty() || !key.contains('@') || !seen.insert(key) {
                return;
            }
            out.push(RecipientSuggestionDto {
                name: if name.is_empty() { address.clone() } else { name },
                address: address.trim().to_string(),
            });
        };
        for contact in self.contacts() {
            for email in contact.email_addresses {
                add(email.name, email.address);
            }
        }
        let _ = self.for_each_item(|_, message| {
            let from = sender_of(message.as_ref());
            add(from.name, from.address);
            let (to, cc, _) = recipients_of(message.as_ref());
            for recipient in to.into_iter().chain(cc) {
                add(recipient.name, recipient.address);
            }
        });
        out.sort_by(|a, b| a.name.to_lowercase().cmp(&b.name.to_lowercase()));
        out.truncate(500);
        out
    }

    pub fn get_attachment(&self, message_id: &str, attachment_id: &str) -> Result<AttachmentPayloadDto, String> {
        let entry = entry_from_hex(message_id)?;
        let node = NodeId::from(hex_u32(attachment_id)?);
        let message = self.backend.open_message(&entry)?;
        let info = attachments_of(message.as_ref())
            .into_iter()
            .find(|item| item.id == attachment_id)
            .ok_or_else(|| "That attachment is no longer in this message.".to_string())?;
        let bytes = self.backend.attachment_bytes(&entry, node)?;
        let encoded = base64::engine::general_purpose::STANDARD.encode(&bytes);
        Ok(AttachmentPayloadDto {
            name: info.name,
            content_type: info.content_type,
            size: bytes.len() as u64,
            content_bytes: encoded,
        })
    }

    pub fn save_attachment(&self, message_id: &str, attachment_id: &str, path: &std::path::Path) -> Result<String, String> {
        let attachment = self.get_attachment(message_id, attachment_id)?;
        let bytes = base64::engine::general_purpose::STANDARD
            .decode(&attachment.content_bytes)
            .map_err(|error| format!("Could not decode the attachment: {error}"))?;
        write_private_file(path, &bytes)?;
        Ok(path.to_string_lossy().to_string())
    }

    fn for_each_item<F: FnMut(&EntryId, &Rc<dyn PstMessage>)>(&self, mut visit: F) -> Result<(), String> {
        for folder in &self.folders {
            let Ok(opened) = self.backend.open_folder(&folder.entry) else {
                continue;
            };
            let Some(contents) = opened.contents_table() else {
                continue;
            };
            let nodes: Vec<NodeId> = contents.rows_matrix().map(|row| NodeId::from(u32::from(row.id()))).collect();
            for node in nodes {
                let Ok(entry) = self.backend.make_entry(node) else {
                    continue;
                };
                let Ok(message) = self.backend.open_message(&entry) else {
                    continue;
                };
                visit(&entry, &message);
            }
        }
        Ok(())
    }

    pub fn contacts(&self) -> Vec<ContactDto> {
        let mut out: Vec<ContactDto> = Vec::new();
        let mut seen: HashSet<String> = HashSet::new();
        let _ = self.for_each_item(|entry, message| {
            let class = message.properties().message_class().unwrap_or_default();
            if !class.starts_with("IPM.Contact") && !class.starts_with("IPM.DistList") {
                return;
            }
            let id = entry_hex(entry);
            if !seen.insert(id.clone()) {
                return;
            }
            let mut display_name = first_text(message.as_ref(), &[0x3001, 0x0037]);
            if display_name.is_empty() {
                display_name = format!(
                    "{} {}",
                    first_text(message.as_ref(), &[0x3A06]),
                    first_text(message.as_ref(), &[0x3A11])
                )
                .trim()
                .to_string();
            }
            let mut emails: Vec<EmailAddress> = Vec::new();
            let mut add_email = |address: String, name: String| {
                let address = address.trim().to_string();
                if !address.contains('@') || emails.iter().any(|item| item.address.eq_ignore_ascii_case(&address)) {
                    return;
                }
                emails.push(EmailAddress {
                    name: if name.is_empty() { display_name.clone() } else { name },
                    address,
                });
            };
            for (address_id, display_id) in [(0x8083, 0x8080), (0x8093, 0x8090), (0x80A3, 0x80A0)] {
                let address = named_text(message.as_ref(), &self.named, PSETID_ADDRESS, address_id);
                let original = named_text(message.as_ref(), &self.named, PSETID_ADDRESS, address_id + 1);
                let fallback = named_text(message.as_ref(), &self.named, PSETID_ADDRESS, display_id);
                add_email(
                    if address.contains('@') { address } else { original },
                    fallback,
                );
            }
            for id in [0x39FE, 0x3003] {
                add_email(text(message.properties().get(id)), String::new());
            }
            if display_name.is_empty() {
                display_name = emails.first().map(|item| item.address.clone()).unwrap_or_else(|| "(no name)".to_string());
            }
            let phones = [0x3A08u16, 0x3A1B, 0x3A1A]
                .into_iter()
                .map(|id| text(message.properties().get(id)))
                .filter(|value| !value.is_empty())
                .collect();
            out.push(ContactDto {
                id,
                display_name,
                email_addresses: emails,
                company_name: first_text(message.as_ref(), &[0x3A16]),
                job_title: first_text(message.as_ref(), &[0x3A17]),
                mobile_phone: first_text(message.as_ref(), &[0x3A1C]),
                business_phones: phones,
            });
        });
        out.sort_by(|a, b| a.display_name.to_lowercase().cmp(&b.display_name.to_lowercase()));
        out
    }

    pub fn calendars(&self) -> Vec<CalendarSourceDto> {
        vec![CalendarSourceDto {
            key: "local|calendar".to_string(),
            calendar_id: "calendar".to_string(),
            mailbox: String::new(),
            name: "Calendar".to_string(),
            color: "#0f6cbd".to_string(),
            owner: String::new(),
            is_default: true,
            can_edit: false,
        }]
    }

    pub fn events(&self, start: &str, end: &str) -> Vec<CalendarEventDto> {
        let range_start = parse_iso(start);
        let range_end = parse_iso(end);
        let mut out: Vec<CalendarEventDto> = Vec::new();
        let _ = self.for_each_item(|entry, message| {
            let class = message.properties().message_class().unwrap_or_default();
            if !class.starts_with("IPM.Appointment") && !class.starts_with("IPM.Schedule.Meeting") {
                return;
            }
            let Some(start_ft) = named_time(message.as_ref(), &self.named, PSETID_APPOINTMENT, 0x820D, 0x0060) else {
                return;
            };
            let end_ft = named_time(message.as_ref(), &self.named, PSETID_APPOINTMENT, 0x820E, 0x0061)
                .unwrap_or(start_ft + 30 * 60 * 10_000_000);
            let event_start = filetime_to_iso(start_ft);
            let event_end = filetime_to_iso(end_ft);
            if event_start.is_empty() || event_end.is_empty() {
                return;
            }
            if let (Some(rs), Some(re), Some(es), Some(ee)) = (
                range_start,
                range_end,
                DateTime::parse_from_rfc3339(&event_start).ok(),
                DateTime::parse_from_rfc3339(&event_end).ok(),
            ) {
                if ee <= rs || es >= re {
                    return;
                }
            }
            let all_day = named_bool(message.as_ref(), &self.named, PSETID_APPOINTMENT, 0x8215)
                || (start_ft % 86_400_000_0000 == 0 && end_ft - start_ft == 86_400_000_0000);
            let location = {
                let value = named_text(message.as_ref(), &self.named, PSETID_APPOINTMENT, 0x8208);
                if value.is_empty() {
                    first_text(message.as_ref(), &[0x3A0D])
                } else {
                    value
                }
            };
            let show_as = match named_integer(message.as_ref(), &self.named, PSETID_APPOINTMENT, 0x8205).unwrap_or(2) {
                0 => "free",
                1 => "tentative",
                3 => "oof",
                4 => "workingElsewhere",
                _ => "busy",
            };
            let (to, cc, _) = recipients_of(message.as_ref());
            let attendees = to
                .into_iter()
                .chain(cc)
                .map(|item| AttendeeDto {
                    name: item.name,
                    address: item.address,
                    kind: "required".to_string(),
                    response: "none".to_string(),
                })
                .collect();
            let organizer = sender_of(message.as_ref());
            let subject = first_text(message.as_ref(), &[0x0037]);
            out.push(CalendarEventDto {
                id: entry_hex(entry),
                subject: if subject.is_empty() { "(no subject)".to_string() } else { subject },
                start: event_start,
                end: event_end,
                is_all_day: all_day,
                location,
                location_address: String::new(),
                location_point: None,
                organizer: if organizer.name.is_empty() { organizer.address } else { organizer.name },
                show_as: show_as.to_string(),
                is_online_meeting: false,
                web_link: String::new(),
                attendees,
                body_preview: preview(&body_plain(message.as_ref())),
                calendar_key: "local|calendar".to_string(),
            });
        });
        out.sort_by(|a, b| a.start.cmp(&b.start));
        out
    }

    pub fn tasks(&self) -> Vec<TaskDto> {
        let mut out: Vec<TaskDto> = Vec::new();
        let _ = self.for_each_item(|entry, message| {
            let class = message.properties().message_class().unwrap_or_default();
            if !class.starts_with("IPM.Task") {
                return;
            }
            let complete = named_bool(message.as_ref(), &self.named, PSETID_TASK, 0x811C);
            let percent = named_integer(message.as_ref(), &self.named, PSETID_TASK, 0x8102).unwrap_or(0);
            let status_number = named_integer(message.as_ref(), &self.named, PSETID_TASK, 0x8101).unwrap_or(0);
            let status = if complete || status_number == 2 || percent >= 100 {
                "completed"
            } else {
                match status_number {
                    1 => "inProgress",
                    3 => "waitingOnOthers",
                    4 => "deferred",
                    _ => "notStarted",
                }
            };
            let due = named_time(message.as_ref(), &self.named, PSETID_TASK, 0x8105, 0xFFFF)
                .map(filetime_to_date)
                .unwrap_or_default();
            let importance = match integer(message.properties().get(0x0017)).unwrap_or(1) {
                0 => "low",
                2 => "high",
                _ => "normal",
            };
            let title = first_text(message.as_ref(), &[0x0037]);
            out.push(TaskDto {
                id: entry_hex(entry),
                list_id: "tasks".to_string(),
                title: if title.is_empty() { "(no title)".to_string() } else { title },
                status: status.to_string(),
                importance: importance.to_string(),
                due,
                notes: body_plain(message.as_ref()),
            });
        });
        out.sort_by(|a, b| {
            if a.status == "completed" && b.status != "completed" {
                std::cmp::Ordering::Greater
            } else if a.status != "completed" && b.status == "completed" {
                std::cmp::Ordering::Less
            } else if a.due.is_empty() && !b.due.is_empty() {
                std::cmp::Ordering::Greater
            } else if !a.due.is_empty() && b.due.is_empty() {
                std::cmp::Ordering::Less
            } else {
                a.due.cmp(&b.due).then_with(|| a.title.cmp(&b.title))
            }
        });
        out
    }

    pub fn task_lists(&self) -> Vec<TaskListDto> {
        vec![TaskListDto {
            id: "tasks".to_string(),
            display_name: "Tasks".to_string(),
            well_known: None,
        }]
    }

    pub fn raw_event(&self, event_id: &str) -> Result<Value, String> {
        let start = "1970-01-01T00:00:00Z";
        let end = "9999-12-31T23:59:59Z";
        let event = self
            .events(start, end)
            .into_iter()
            .find(|item| item.id == event_id)
            .ok_or_else(|| "That appointment is no longer in this file.".to_string())?;
        let mut value = serde_json::to_value(event).map_err(|error| error.to_string())?;
        if let Some(object) = value.as_object_mut() {
            object.insert("source".to_string(), json!("Outlook PST/OST file"));
        }
        Ok(value)
    }
}

fn normalize_subject(subject: &str) -> String {
    let mut value = subject.trim();
    loop {
        let lower = value.to_lowercase();
        if lower.starts_with("fwd:") {
            value = value[4..].trim_start();
        } else if lower.starts_with("re:") || lower.starts_with("fw:") {
            value = value[3..].trim_start();
        } else {
            break;
        }
    }
    value.to_lowercase()
}

fn well_known_folder(name: &str) -> Option<&'static str> {
    match name.trim().to_lowercase().as_str() {
        "inbox" => Some("inbox"),
        "drafts" => Some("drafts"),
        "sent items" | "sent" => Some("sentitems"),
        "outbox" => Some("outbox"),
        "deleted items" | "deleted" => Some("deleteditems"),
        "junk email" | "junk e-mail" | "junk" => Some("junkemail"),
        "archive" => Some("archive"),
        _ => None,
    }
}

fn is_non_mail_folder(name: &str) -> bool {
    matches!(
        name.trim().to_lowercase().as_str(),
        "calendar"
            | "contacts"
            | "tasks"
            | "notes"
            | "journal"
            | "rss feeds"
            | "sync issues"
            | "conversation history"
            | "quick contacts"
    )
}

fn is_mail_class(class: &str) -> bool {
    class.starts_with("IPM.Note") || class.starts_with("IPM.Schedule") || class.starts_with("REPORT.")
}

fn sender_of(message: &dyn PstMessage) -> EmailAddress {
    let name = first_text(message, &[0x0C1A, 0x0042, 0x0065, 0x3001]);
    let mut address = String::new();
    for id in [0x5D01u16, 0x5D02, 0x0065, 0x0C1F, 0x39FE, 0x3003] {
        let value = text(message.properties().get(id));
        if value.contains('@') {
            address = value;
            break;
        }
        if address.is_empty() {
            address = value;
        }
    }
    EmailAddress {
        name: if name.is_empty() { address.clone() } else { name },
        address,
    }
}

fn parse_display_recipients(value: &str) -> Vec<EmailAddress> {
    let mut out = Vec::new();
    for part in value.split(';') {
        let entry = part.trim();
        if entry.is_empty() {
            continue;
        }
        if let (Some(open), Some(close)) = (entry.find('<'), entry.rfind('>')) {
            let name = entry[..open].trim().trim_matches('"').to_string();
            let address = entry[open + 1..close].trim().to_string();
            out.push(EmailAddress { name, address });
        } else if entry.contains('@') {
            out.push(EmailAddress {
                name: entry.to_string(),
                address: entry.to_string(),
            });
        } else {
            out.push(EmailAddress {
                name: entry.to_string(),
                address: String::new(),
            });
        }
    }
    out
}

fn recipients_of(message: &dyn PstMessage) -> (Vec<EmailAddress>, Vec<EmailAddress>, Vec<EmailAddress>) {
    let mut to = Vec::new();
    let mut cc = Vec::new();
    let mut bcc = Vec::new();
    if let Some(table) = message.recipient_table() {
        let rows = table_rows(table, &[0x0C15, 0x3001, 0x39FE, 0x3003, 0x0C1A, 0x3002]);
        for (_, values) in rows {
            let kind = values.get(&0x0C15).and_then(|value| integer(Some(value))).unwrap_or(1) & 0x0F;
            let address = text(values.get(&0x39FE));
            let address = if address.contains('@') {
                address
            } else {
                text(values.get(&0x3003))
            };
            let address = if address.contains('@') { address } else { String::new() };
            let mut name = text(values.get(&0x3001));
            if name.is_empty() {
                name = text(values.get(&0x0C1A));
            }
            if name.is_empty() {
                name = text(values.get(&0x3002));
            }
            if name.is_empty() {
                name = address.clone();
            }
            if name.is_empty() && address.is_empty() {
                continue;
            }
            let entry = EmailAddress { name, address };
            match kind {
                2 => cc.push(entry),
                3 => bcc.push(entry),
                _ => to.push(entry),
            }
        }
    }
    if to.is_empty() {
        to = parse_display_recipients(&first_text(message, &[0x0E04]));
    }
    if cc.is_empty() {
        cc = parse_display_recipients(&first_text(message, &[0x0E03]));
    }
    (to, cc, bcc)
}

fn body_plain(message: &dyn PstMessage) -> String {
    let plain = first_text(message, &[0x1000]);
    if !plain.is_empty() {
        return plain;
    }
    let html = text(message.properties().get(0x1013));
    strip_html(&html)
}

fn body_html(message: &dyn PstMessage) -> String {
    let html = match message.properties().get(0x1013) {
        Some(PropertyValue::Binary(value)) => {
            String::from_utf8_lossy(value.buffer()).trim_matches('\0').to_string()
        }
        Some(PropertyValue::Unicode(value)) => clean(value.to_string()),
        Some(PropertyValue::String8(value)) => clean(value.to_string()),
        _ => String::new(),
    };
    if !html.trim().is_empty() {
        return html;
    }
    let plain = first_text(message, &[0x1000]);
    format!(
        "<div style=\"white-space: pre-wrap; font-family: Segoe UI, sans-serif;\">{}</div>",
        html_escape(&plain).replace("\r\n", "\n").replace('\n', "<br>")
    )
}

fn attachments_of(message: &dyn PstMessage) -> Vec<AttachmentInfoDto> {
    let Some(table) = message.attachment_table() else {
        return Vec::new();
    };
    let rows = table_rows(
        table,
        &[0x3001, 0x3704, 0x3707, 0x370E, 0x0E20, 0x3712, 0x3705, 0x7FFE, 0x370B],
    );
    let mut out = Vec::new();
    for (node, values) in rows {
        let mut name = text(values.get(&0x3707));
        if name.is_empty() {
            name = text(values.get(&0x3704));
        }
        if name.is_empty() {
            name = text(values.get(&0x3001));
        }
        if name.is_empty() {
            name = "attachment".to_string();
        }
        let mut content_type = text(values.get(&0x370E));
        if content_type.is_empty() {
            content_type = guess_content_type(&name).to_string();
        }
        let size = values
            .get(&0x0E20)
            .or_else(|| values.get(&0x370B))
            .and_then(|value| integer(Some(value)))
            .unwrap_or(0)
            .max(0) as u64;
        let is_inline = !text(values.get(&0x3712)).is_empty() || boolean(values.get(&0x7FFE));
        out.push(AttachmentInfoDto {
            id: format!("{:08x}", u32::from(node)),
            name,
            content_type,
            size,
            is_inline,
        });
    }
    out
}

fn guess_content_type(name: &str) -> &'static str {
    let lower = name.to_lowercase();
    if lower.ends_with(".pdf") {
        "application/pdf"
    } else if lower.ends_with(".png") {
        "image/png"
    } else if lower.ends_with(".jpg") || lower.ends_with(".jpeg") {
        "image/jpeg"
    } else if lower.ends_with(".gif") {
        "image/gif"
    } else if lower.ends_with(".txt") {
        "text/plain"
    } else if lower.ends_with(".html") || lower.ends_with(".htm") {
        "text/html"
    } else if lower.ends_with(".eml") {
        "message/rfc822"
    } else if lower.ends_with(".ics") {
        "text/calendar"
    } else if lower.ends_with(".vcf") {
        "text/vcard"
    } else {
        "application/octet-stream"
    }
}

fn table_rows(table: &Rc<dyn TableContext>, wanted: &[u16]) -> Vec<(NodeId, HashMap<u16, PropertyValue>)> {
    let info = table.context();
    let columns = info.columns();
    let mut out = Vec::new();
    for row in table.rows_matrix() {
        let Ok(cells) = row.columns(info) else {
            continue;
        };
        let mut values: HashMap<u16, PropertyValue> = HashMap::new();
        for (index, column) in columns.iter().enumerate() {
            let prop_id = column.prop_id();
            if !wanted.contains(&prop_id) {
                continue;
            }
            let Some(cell) = cells.get(index).and_then(|item| item.as_ref()) else {
                continue;
            };
            let value = match cell {
                TableRowColumnValue::Small(value) => value.clone(),
                other => match table.read_column(other, column.prop_type()) {
                    Ok(value) => value,
                    Err(_) => continue,
                },
            };
            values.insert(prop_id, value);
        }
        out.push((NodeId::from(u32::from(row.id())), values));
    }
    out
}

fn build_named_props(backend: &Backend) -> NamedProps {
    let mut props = NamedProps::default();
    let store = backend.store();
    let Ok(map) = store.named_property_map() else {
        return props;
    };
    let entries = map.properties().stream_entry().unwrap_or_default();
    // Use the GUID stream directly: lookup_guid in outlook-pst-ost 1.3.0 adds 3 to the index again.
    let guids = map.properties().stream_guid().unwrap_or_default();
    for entry in entries {
        let set = match entry.guid() {
            NamedPropertyGuid::None => continue,
            NamedPropertyGuid::Mapi => PS_MAPI,
            NamedPropertyGuid::PublicStrings => PS_PUBLIC_STRINGS,
            NamedPropertyGuid::GuidIndex(index) => match guids.get(index as usize) {
                Some(guid) => guid_key(guid),
                None => continue,
            },
        };
        match entry.id() {
            NamedPropertyId::Number(lid) => {
                props.ids.insert((set, lid), entry.prop_id());
            }
            NamedPropertyId::StringOffset(offset) if set == PS_PUBLIC_STRINGS => {
                if let Ok(value) = map.properties().lookup_string(offset) {
                    let bytes = value.buffer();
                    let units: Vec<u16> = bytes
                        .chunks_exact(2)
                        .map(|chunk| u16::from_le_bytes([chunk[0], chunk[1]]))
                        .collect();
                    let name = String::from_utf16_lossy(&units);
                    if name.eq_ignore_ascii_case("Keywords")
                        || name.eq_ignore_ascii_case("urn:schemas-microsoft-com:office:office#Keywords")
                    {
                        props.keywords = Some(entry.prop_id());
                    }
                }
            }
            _ => {}
        }
    }
    props
}

fn parse_iso(value: &str) -> Option<DateTime<Utc>> {
    DateTime::parse_from_rfc3339(value).ok().map(|value| value.with_timezone(&Utc))
}

fn write_private_file(path: &std::path::Path, bytes: &[u8]) -> Result<(), String> {
    if let Some(parent) = path.parent() {
        std::fs::create_dir_all(parent).map_err(|error| format!("Could not create the folder: {error}"))?;
    }
    std::fs::write(path, bytes).map_err(|error| format!("Could not write the file: {error}"))?;
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        let _ = std::fs::set_permissions(path, std::fs::Permissions::from_mode(0o600));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn filetime_conversion() {
        assert_eq!(filetime_to_iso(133_801_632_000_000_000), "2025-01-01T00:00:00Z");
        assert_eq!(filetime_to_date(133_801_632_000_000_000), "2025-01-01");
    }

    #[test]
    fn hex_ids_round_trip() {
        assert_eq!(hex_u32("0000000a").unwrap(), 10);
        assert_eq!(normalize_subject("RE: Fwd: Hello"), "hello");
        assert_eq!(weekday_name(0), "MO");
    }
}
