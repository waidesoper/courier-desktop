//! Syncs messages into the offline PST store with Courier's writer and reads them back with
//! Courier's reader. Covers folders, index de-duplication, bodies, categories and attachments.

use std::collections::BTreeMap;
use std::path::PathBuf;

use base64::Engine;
use courier_desktop_lib::offline::{
    self, OfflineAddress, OfflineAttachmentInput, OfflineFolderEntry, OfflineMessageInput,
};
use courier_desktop_lib::pst::{Mailbox, MessageQuery};

fn temp_dir() -> PathBuf {
    std::env::temp_dir().join(format!("courier-offline-{}", uuid::Uuid::new_v4()))
}

fn address(name: &str, email: &str) -> OfflineAddress {
    OfflineAddress {
        name: name.to_string(),
        address: email.to_string(),
    }
}

#[test]
fn offline_pst_round_trip_and_index() {
    let dir = temp_dir();
    let account = "tenant:user";
    let mut folders = BTreeMap::new();
    folders.insert(
        "g-inbox".to_string(),
        OfflineFolderEntry {
            path: vec!["Inbox".to_string()],
            well_known: Some("inbox".to_string()),
        },
    );
    folders.insert(
        "g-projects".to_string(),
        OfflineFolderEntry {
            path: vec!["Inbox".to_string(), "Projects".to_string()],
            well_known: None,
        },
    );
    offline::set_folders_at(&dir, account, folders).unwrap();

    let attachment = OfflineAttachmentInput {
        name: "note.txt".to_string(),
        content_type: "text/plain".to_string(),
        content_base64: base64::engine::general_purpose::STANDARD.encode(b"offline bytes"),
        is_inline: false,
    };
    let first = OfflineMessageInput {
        graph_id: "AAMkAGraphId1".to_string(),
        change_key: "ck1".to_string(),
        folder_path: vec!["Inbox".to_string()],
        subject: "Offline hello".to_string(),
        from: address("Sender One", "one@example.invalid"),
        to: vec![address("Alice", "alice@example.invalid")],
        cc: vec![address("Bob", "bob@example.invalid")],
        received_date_time: "2025-01-01T10:00:00Z".to_string(),
        sent_date_time: Some("2025-01-01T09:59:00Z".to_string()),
        is_read: false,
        importance: "high".to_string(),
        categories: vec!["Work".to_string(), "Blue".to_string()],
        body_text: "Hello offline world".to_string(),
        body_html: "<p>Hello <strong>offline</strong> world</p>".to_string(),
        internet_message_id: "<offline-1@example.invalid>".to_string(),
        attachments: vec![attachment],
        ..Default::default()
    };
    let second = OfflineMessageInput {
        graph_id: "AAMkAGraphId2".to_string(),
        change_key: "ck2".to_string(),
        folder_path: vec!["Inbox".to_string(), "Projects".to_string()],
        subject: "Nested folder mail".to_string(),
        from: address("Project Bot", "bot@example.invalid"),
        received_date_time: "2025-01-02T10:00:00Z".to_string(),
        body_text: "Project note".to_string(),
        is_read: true,
        ..Default::default()
    };

    let result = offline::append_at(&dir, account, "alice@example.invalid", &[first.clone(), second.clone()]).unwrap();
    assert_eq!(result.appended, 2);
    assert_eq!(result.skipped, 0);

    let summary = offline::summary_at(&dir, account);
    assert!(summary.exists);
    assert_eq!(summary.message_count, 2);
    assert_eq!(summary.folder_count, 2);
    assert!(summary.size_bytes > 0);
    assert!(summary.last_sync.is_some());

    // A repeated sync must not add copies.
    let again = offline::append_at(&dir, account, "alice@example.invalid", &[first.clone(), second.clone()]).unwrap();
    assert_eq!(again.appended, 0);
    assert_eq!(again.skipped, 2);

    // A remote copy that changed later is skipped too: append never rewrites an existing item.
    let mut changed = first.clone();
    changed.change_key = "ck1-changed".to_string();
    let changed_result = offline::append_at(&dir, account, "alice@example.invalid", &[changed]).unwrap();
    assert_eq!(changed_result.appended, 0);
    assert_eq!(changed_result.skipped, 1);

    let state = offline::state_at(&dir, account);
    assert_eq!(state.messages.len(), 2);
    assert_eq!(state.messages["AAMkAGraphId1"].change_key, "ck1");
    assert_eq!(state.messages["AAMkAGraphId1"].folder_path, vec!["Inbox".to_string()]);

    let pst_path = PathBuf::from(&summary.path);
    let mailbox = Mailbox::open(&pst_path).unwrap();
    let folder_list = mailbox.list_folders();
    let inbox = folder_list
        .iter()
        .find(|folder| folder.well_known.as_deref() == Some("inbox"))
        .expect("Inbox folder");
    let projects = folder_list
        .iter()
        .find(|folder| folder.display_name == "Projects")
        .expect("Projects folder");
    assert_eq!(projects.parent_folder_id.as_deref(), Some(inbox.id.as_str()));

    let page = mailbox.list_messages(&MessageQuery {
        folder_id: Some("inbox".to_string()),
        ..Default::default()
    });
    assert_eq!(page.items.len(), 1);
    let item = &page.items[0];
    assert_eq!(item.subject, "Offline hello");
    assert_eq!(item.from.address, "one@example.invalid");
    assert_eq!(item.to_recipients[0].address, "alice@example.invalid");
    assert!(!item.is_read);
    assert!(item.has_attachments);
    assert_eq!(item.importance, "high");
    assert_eq!(item.categories, vec!["Work".to_string(), "Blue".to_string()]);

    let detail = mailbox.get_message(&item.id).unwrap();
    assert!(detail.body_html.contains("Hello <strong>offline</strong> world"));
    assert_eq!(detail.cc_recipients[0].address, "bob@example.invalid");
    assert_eq!(detail.internet_message_id, "<offline-1@example.invalid>");
    assert_eq!(detail.attachments.len(), 1);
    let payload = mailbox.get_attachment(&item.id, &detail.attachments[0].id).unwrap();
    let bytes = base64::engine::general_purpose::STANDARD
        .decode(payload.content_bytes.as_bytes())
        .unwrap();
    assert_eq!(bytes, b"offline bytes");

    let projects_page = mailbox.list_messages(&MessageQuery {
        folder_id: Some(projects.id.clone()),
        ..Default::default()
    });
    assert_eq!(projects_page.items.len(), 1);
    assert_eq!(projects_page.items[0].subject, "Nested folder mail");

    // Graph folder ids resolve to the folder ids the reader uses.
    assert_eq!(offline::resolve_folder_at(&dir, account, "g-inbox").unwrap(), Some("inbox".to_string()));
    assert_eq!(
        offline::resolve_folder_at(&dir, account, "g-projects").unwrap(),
        Some(projects.id.clone())
    );
    assert_eq!(offline::resolve_folder_at(&dir, account, "missing").unwrap(), None);

    let _ = std::fs::remove_dir_all(&dir);
}
