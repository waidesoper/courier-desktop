//! Reads real PST files written by pstsmith through Courier's reader.
//! Covers mail with recipients, categories and an attachment, plus calendar, contacts and tasks.

use std::path::PathBuf;

use courier_desktop_lib::pst::{Mailbox, MessageQuery};
use pstsmith::{
    UnicodePstAttachment, UnicodePstFile, UnicodePstImportance, UnicodePstMessage, UnicodePstNamedProperty,
    UnicodePstProperty, UnicodePstPropertyName, UnicodePstRecipient, UnicodePstRecipientType,
    UnicodePstSender, UnicodePstValue,
};

const FT_2025_01_01: i64 = 133_801_632_000_000_000;
const OLE_TAIL: [u8; 8] = [0xC0, 0, 0, 0, 0, 0, 0, 0x46];

fn temp_path(name: &str) -> PathBuf {
    std::env::temp_dir().join(format!("courier-{}-{}.pst", name, uuid::Uuid::new_v4()))
}

fn named(set: [u8; 16], lid: u32, value: UnicodePstValue<'_>) -> UnicodePstNamedProperty<'_> {
    UnicodePstNamedProperty {
        set,
        name: UnicodePstPropertyName::Lid(lid),
        value,
    }
}

fn base_message<'a>(class: &'a str, subject: &'a str, body: &'a str) -> UnicodePstMessage<'a> {
    UnicodePstMessage {
        message_class: class,
        subject,
        sender: Some(UnicodePstSender {
            name: "Sender Name",
            email: "sender@sender.example",
            address_type: "SMTP",
        }),
        recipients: &[],
        body,
        html_body: None,
        message_id: Some("<courier-test@example.invalid>"),
        delivery_time: Some(FT_2025_01_01),
        creation_time: FT_2025_01_01,
        last_modification_time: FT_2025_01_01,
        search_key: None,
        is_read: true,
        importance: UnicodePstImportance::Normal,
        client_submit_time: None,
        categories: &[],
        transport_headers: None,
        unsent: false,
        named_properties: &[],
        properties: &[],
    }
}

#[test]
fn reads_mail_recipients_categories_and_attachment() {
    let path = temp_path("mail");
    let recipients = [
        UnicodePstRecipient {
            name: "Alice To",
            email: "alice@example.invalid",
            recipient_type: UnicodePstRecipientType::To,
            properties: &[],
        },
        UnicodePstRecipient {
            name: "Bob Cc",
            email: "bob@example.invalid",
            recipient_type: UnicodePstRecipientType::Cc,
            properties: &[],
        },
        UnicodePstRecipient {
            name: "Carol Bcc",
            email: "carol@example.invalid",
            recipient_type: UnicodePstRecipientType::Bcc,
            properties: &[],
        },
    ];
    let message = UnicodePstMessage {
        subject: "Quarterly report",
        recipients: &recipients,
        body: "Hello from the PST file.",
        html_body: Some("<p>Hello from <strong>the PST file</strong>.</p>"),
        importance: UnicodePstImportance::High,
        categories: &["Work", "Urgent"],
        ..base_message("IPM.Note", "Quarterly report", "Hello from the PST file.")
    };
    let attachments = [
        UnicodePstAttachment {
            filename: "report.txt",
            mime_type: "text/plain",
            content_id: None,
            data: b"hello pst",
            stream: None,
            hidden: false,
            attached_message: None,
        },
        UnicodePstAttachment {
            filename: "notes.txt",
            mime_type: "text/plain",
            content_id: None,
            data: b"second file",
            stream: None,
            hidden: false,
            attached_message: None,
        },
    ];
    drop(UnicodePstFile::create_with_attachments(&path, &message, &attachments).unwrap());

    let mailbox = Mailbox::open(&path).expect("open PST");
    let folders = mailbox.list_folders();
    assert!(
        folders.iter().any(|folder| folder.well_known.as_deref() == Some("inbox")),
        "folders: {folders:?}"
    );
    let page = mailbox.list_messages(&MessageQuery {
        folder_id: Some("inbox".to_string()),
        ..Default::default()
    });
    assert_eq!(page.items.len(), 1);
    let item = &page.items[0];
    assert_eq!(item.subject, "Quarterly report");
    assert_eq!(item.from.name, "Sender Name");
    assert_eq!(item.from.address, "sender@sender.example");
    assert_eq!(item.to_recipients[0].address, "alice@example.invalid");
    assert_eq!(item.importance, "high");
    assert_eq!(item.categories, vec!["Work".to_string(), "Urgent".to_string()]);
    assert!(item.has_attachments);
    assert_eq!(item.received_date_time, "2025-01-01T00:00:00Z");

    let detail = mailbox.get_message(&item.id).expect("message detail");
    assert!(detail.body_html.contains("the PST file"));
    assert_eq!(detail.cc_recipients[0].address, "bob@example.invalid");
    assert_eq!(detail.bcc_recipients[0].address, "carol@example.invalid");
    assert_eq!(detail.attachments.len(), 2);
    assert!(detail.attachments.iter().any(|item| item.name == "notes.txt"));
    let attachment = detail
        .attachments
        .iter()
        .find(|item| item.name == "report.txt")
        .unwrap();
    let payload = mailbox.get_attachment(&item.id, &attachment.id).expect("attachment");
    use base64::Engine as _;
    let bytes = base64::engine::general_purpose::STANDARD.decode(payload.content_bytes).unwrap();
    assert_eq!(bytes, b"hello pst");

    let found = mailbox.list_messages(&MessageQuery {
        folder_id: Some("inbox".to_string()),
        search: Some("quarterly".to_string()),
        ..Default::default()
    });
    assert_eq!(found.items.len(), 1);
    let missing = mailbox.list_messages(&MessageQuery {
        folder_id: Some("inbox".to_string()),
        search: Some("not there".to_string()),
        ..Default::default()
    });
    assert!(missing.items.is_empty());

    drop(mailbox);
    let _ = std::fs::remove_file(path);
}

#[test]
fn reads_calendar_contacts_and_tasks() {
    let calendar_guid = pstsmith::guid_bytes(0x0006_2002, 0, 0, OLE_TAIL);
    let address_guid = pstsmith::guid_bytes(0x0006_2004, 0, 0, OLE_TAIL);
    let task_guid = pstsmith::guid_bytes(0x0006_2003, 0, 0, OLE_TAIL);

    // Appointment
    let calendar_path = temp_path("calendar");
    let appointment_props = [
        named(calendar_guid, 0x820D, UnicodePstValue::Time(FT_2025_01_01)),
        named(calendar_guid, 0x820E, UnicodePstValue::Time(FT_2025_01_01 + 3_600 * 10_000_000)),
        named(calendar_guid, 0x8208, UnicodePstValue::Unicode("Job site")),
        named(calendar_guid, 0x8215, UnicodePstValue::Boolean(false)),
    ];
    let appointment = UnicodePstMessage {
        named_properties: &appointment_props,
        ..base_message("IPM.Appointment", "Site visit", "Bring the keys.")
    };
    drop(UnicodePstFile::create_in_folder(&calendar_path, &["Calendar"], &appointment).unwrap());
    let mailbox = Mailbox::open(&calendar_path).expect("open calendar PST");
    let events = mailbox.events("2024-12-31T00:00:00Z", "2025-01-03T00:00:00Z");
    assert_eq!(events.len(), 1, "events: {events:?}");
    assert_eq!(events[0].subject, "Site visit");
    assert_eq!(events[0].start, "2025-01-01T00:00:00Z");
    assert_eq!(events[0].end, "2025-01-01T01:00:00Z");
    assert_eq!(events[0].location, "Job site");
    assert_eq!(events[0].organizer, "Sender Name");
    assert!(mailbox.events("2025-02-01T00:00:00Z", "2025-02-02T00:00:00Z").is_empty());
    assert_eq!(mailbox.calendars().len(), 1);
    drop(mailbox);
    let _ = std::fs::remove_file(calendar_path);

    // Contact
    let contact_path = temp_path("contact");
    let contact_props = [
        UnicodePstProperty { id: 0x3A16, value: UnicodePstValue::Unicode("Manion Plumbing") },
        UnicodePstProperty { id: 0x3A17, value: UnicodePstValue::Unicode("Office Manager") },
        UnicodePstProperty { id: 0x3A1C, value: UnicodePstValue::Unicode("0400 000 000") },
        UnicodePstProperty { id: 0x3A08, value: UnicodePstValue::Unicode("08 9000 0000") },
    ];
    let contact_named = [named(address_guid, 0x8083, UnicodePstValue::Unicode("jane@example.invalid"))];
    let contact = UnicodePstMessage {
        properties: &contact_props,
        named_properties: &contact_named,
        ..base_message("IPM.Contact", "Jane Doe", "")
    };
    drop(UnicodePstFile::create_in_folder(&contact_path, &["Contacts"], &contact).unwrap());
    let mailbox = Mailbox::open(&contact_path).expect("open contact PST");
    let contacts = mailbox.contacts();
    assert_eq!(contacts.len(), 1, "contacts: {contacts:?}");
    assert_eq!(contacts[0].display_name, "Jane Doe");
    assert_eq!(contacts[0].company_name, "Manion Plumbing");
    assert_eq!(contacts[0].job_title, "Office Manager");
    assert_eq!(contacts[0].mobile_phone, "0400 000 000");
    assert_eq!(contacts[0].business_phones, vec!["08 9000 0000".to_string()]);
    assert_eq!(contacts[0].email_addresses[0].address, "jane@example.invalid");
    assert!(mailbox.recipients().iter().any(|item| item.address == "jane@example.invalid"));
    drop(mailbox);
    let _ = std::fs::remove_file(contact_path);

    // Task
    let task_path = temp_path("task");
    let task_props = [
        named(task_guid, 0x8105, UnicodePstValue::Time(FT_2025_01_01)),
        named(task_guid, 0x8101, UnicodePstValue::Integer32(1)),
    ];
    let task = UnicodePstMessage {
        named_properties: &task_props,
        ..base_message("IPM.Task", "Order parts", "Call the supplier.")
    };
    drop(UnicodePstFile::create_in_folder(&task_path, &["Tasks"], &task).unwrap());
    let mailbox = Mailbox::open(&task_path).expect("open task PST");
    let lists = mailbox.task_lists();
    assert_eq!(lists[0].id, "tasks");
    let tasks = mailbox.tasks();
    assert_eq!(tasks.len(), 1, "tasks: {tasks:?}");
    assert_eq!(tasks[0].title, "Order parts");
    assert_eq!(tasks[0].status, "inProgress");
    assert_eq!(tasks[0].due, "2025-01-01");
    assert!(tasks[0].notes.contains("supplier"));
    drop(mailbox);
    let _ = std::fs::remove_file(task_path);
}
