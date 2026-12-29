# Courier for Windows and Linux

Courier is a desktop app for Microsoft 365 and local Outlook data files. It shows mail, calendar,
contacts and tasks in one window. It is built with **Tauri 2**, so it is **not Electron**: it uses
the web view that comes with the operating system (WebView2 on Windows, WebKitGTK on Linux) and a
Rust backend.

## Outlook PST/OST files

Courier opens Outlook `.pst` (Personal Storage Table) and `.ost` (Offline Storage Table) files from
the computer:

- **Mail**: folders with unread counts, message list, search and advanced filters, reading pane,
  HTML and text bodies, recipients, categories, importance and attachments.
- **Attachments**: preview PDFs and images, or save them to disk.
- **Calendar**: appointments from the file in the month and week views.
- **Contacts**: names, email addresses, company, job title and phone numbers.
- **Tasks**: title, due date, status, importance and notes.

Click **Open file** in the top bar, or **Open PST/OST file** on the welcome screen or in Settings.
Courier remembers open files and opens them again at the next start.

**Read-only:** Courier never writes to a PST or OST file and never changes it. You can read, search
and save attachments. You cannot send mail from a local file, delete items, move items or sync an OST
file with Exchange. To keep Outlook's cache safe, close Outlook before you open a live `.ost` file,
or open a copy of it.

“ODT” is an OpenDocument text file, not an Outlook mailbox. Courier does not open `.odt` files as
mailboxes.

### How it reads Outlook files

The Rust backend uses the MIT-licensed [`outlook-pst-ost`](https://crates.io/crates/outlook-pst-ost)
reader. It reads Unicode and ANSI PST files and Outlook 2013+ 4K OST files. Each open file has its
own worker thread, so parsing a large mailbox does not block the window.

Encrypted or password-protected PST/OST files are not supported. If a file cannot be read, Courier
shows the reader error and leaves the file untouched.

## Microsoft 365

The desktop app keeps the Microsoft 365 features of the Nextcloud app: delegated mailboxes, send-as
addresses, categories, mail templates, signatures, quick actions, calendar and tasks. Microsoft
Graph is called directly from the app. The Nextcloud server is not needed.

Sign-in runs in the system web browser and returns to Courier on `http://localhost:53682/callback`.

## Offline mail

Courier can save a Microsoft 365 account's mail on this computer as an Outlook **PST** file, so mail
is still readable without a connection.

1. Open **Settings → Offline mail**.
2. Click **Sync mail** for an account. Courier reads the folders and the newest 500 messages of
   each mail folder from Microsoft Graph, with their bodies and file attachments (up to 20 MB per
   attachment and 25 MB per message), and writes them into a Unicode PST file.
3. The first sync creates the file at:
   - Windows: `%APPDATA%\com.waidesoper.courier\offline\<account>.pst`
   - Linux: `~/.local/share/com.waidesoper.courier/offline/<account>.pst`

When Microsoft 365 cannot be reached, Courier reads mail (folders, message list, message bodies,
attachments and search) from that PST copy. Settings shows the file path. You can also open the
file in Outlook, or open it in Courier with **Open PST/OST file**.

To try offline reading while online, tick **Use the offline copy for mail** in Settings. Courier then
reads mail only from the PST file and does not contact Microsoft 365 for mail. Calendar, contacts
and tasks still use Microsoft 365.

Each sync appends only mail that is not in the file yet. A message that changed or was deleted
online keeps its first saved copy, because the PST writer adds items and does not rewrite them.
Signing out of an account leaves its offline file on disk; delete the `.pst` and `.index.json` files
in the `offline` folder to remove it.

## 1. Register the desktop redirect URI

Use the same Entra app registration as the Nextcloud app, or make a new one:

1. Open the Entra admin center, then **App registrations** and your Courier app.
2. **Authentication** → **Add a platform** → **Mobile and desktop applications**.
3. Add this redirect URI:

   ```
   http://localhost:53682/callback
   ```

4. Add the Microsoft Graph delegated permissions listed in the Nextcloud app README (the same list
   is shown in Courier Settings). If users cannot consent, grant admin consent.
5. Copy the **Application (client) ID**.

In Courier Settings, paste the client ID and tenant, save, then click **Sign in with Microsoft**.

## 2. Build

You need [Bun](https://bun.sh) 1.2+ and Rust 1.92+.

### Linux (Debian/Ubuntu)

```bash
sudo apt install libwebkit2gtk-4.1-dev libgtk-3-dev libsoup-3.0-dev librsvg2-dev \
  libayatana-appindicator3-dev patchelf build-essential curl wget file
bun install
bun run tauri build --bundles deb,appimage
```

The packages are written to `src-tauri/target/release/bundle/`.

### Linux (NixOS)

```bash
nix develop
cargo test --manifest-path src-tauri/Cargo.toml
bun run tauri build --no-bundle
```

The flake keeps Cargo output outside the project folder, in `~/.cache/courier-desktop-target`
(override it with `CARGO_TARGET_DIR`). The binary is
`~/.cache/courier-desktop-target/release/courier-desktop`. To make a `.deb` or AppImage with Nix,
use `--bundles deb` or `--bundles appimage`.

### Windows

Install Rust (MSVC toolchain), the Visual Studio C++ Build Tools and Bun. WebView2 is already on
Windows 10 and 11. Then run in PowerShell:

```powershell
bun install
bun run tauri build --bundles nsis
```

The installer is in `src-tauri\target\release\bundle\nsis\`.

### Windows and Linux installers from GitHub Actions

`.github/workflows/build.yml` builds native packages on both systems: `.deb` and `.AppImage` on
Ubuntu, and an NSIS `.exe` installer on Windows.

To publish a release:

1. Set the new version in `package.json` and `src-tauri/tauri.conf.json` (for example `1.0.1`).
2. Commit the change, then push a matching tag:

```bash
git tag v1.0.1
git push origin main v1.0.1
```

The workflow builds both systems and creates a GitHub Release named `Courier 1.0.1` with generated
notes. It attaches the `.deb`, `.AppImage` and `.exe` installers, their update signatures, and
`latest.json` to the release. It then updates the `update-stable` channel release with the new
`latest.json`. If a release for that tag already exists, the workflow uploads the files again.
The version in the tag must match `package.json` and `src-tauri/tauri.conf.json`, or the workflow
stops before it builds.

When you run the workflow by hand, it builds the packages and keeps them as workflow artifacts; it
does not create a release unless you set `release_version` (for example `1.0.1`). The version must
match the two version fields. You can fill the optional `client_id`, `tenant`, `app_name` and
`identifier` fields to make an organisation package (see below). With `release_version` set, the
workflow publishes an organisation release with the tag `org-<channel>-v<version>` and updates
that organisation's own update channel. It never changes the standard Courier channel.

### App updates

Installed apps check GitHub Releases for signed updates. **Settings → Updates → Check for updates**
checks the build's update channel, downloads and installs a newer signed version, and restarts the
app. Settings and offline mail stay because the bundle identifier does not change.

Update channels keep builds apart:

- Standard Courier uses channel `stable` and reads
  `https://github.com/waidesoper/courier-desktop/releases/download/update-stable/latest.json`.
- An organisation build uses channel `org-<bundle identifier>` when it has its own identifier. If it
  keeps the default identifier, it uses `org-<Entra client ID>` instead. Its app reads
  `https://github.com/waidesoper/courier-desktop/releases/download/update-org-.../latest.json`.

So standard Courier, Manion Plumbing, and any other organisation build do not update each other.
Each channel is a small GitHub prerelease with the tag `update-<channel>` that holds only
`latest.json`; keep those releases. The installers and signatures stay on the normal version
releases.

Updates are signed with a Tauri updater key. The public key is in `src-tauri/tauri.conf.json`. Keep
the private key secret and backed up: without it, installed apps cannot install new updates unless
they are reinstalled. Locally, the key is `~/.tauri/courier-desktop.key` (mode 0600). In GitHub
Actions, it is the repository secret `TAURI_SIGNING_PRIVATE_KEY`. If the key has a password, also
set `TAURI_SIGNING_PRIVATE_KEY_PASSWORD`. Local builds with installers or update files need the
key path in `TAURI_SIGNING_PRIVATE_KEY`, for example:

```bash
export TAURI_SIGNING_PRIVATE_KEY="$HOME/.tauri/courier-desktop.key"
```

Limits:

- Linux: the AppImage updates itself. The `.deb` package cannot update itself; install the new
  `.deb` from the release page.
- Windows: the NSIS installer updates itself. Windows may show a SmartScreen warning unless the
  installer is code signed too.

## Package for your organisation (app ID and tenant already filled)

You can bake your Entra application (client) ID and tenant into the package. Users then do not
type them: Settings shows both values already filled in, and **Sign in with Microsoft** uses them.
Users can still replace them with their own values in Settings.

You can also set an app name and bundle identifier. Use both to install your package beside the
standard Courier. Use only a new name to replace Courier with your branded package.

```bash
bun run package:org -- --client-id <GUID> --tenant <tenant> \
  --name "Contoso Mail" --identifier com.contoso.mail
```

Linux (NixOS):

```bash
nix develop -c sh -c 'bun run package:org -- --client-id <GUID> --tenant <tenant>'
```

Linux (Debian/Ubuntu) or Windows:

```bash
bun run package:org -- --client-id <GUID> --tenant <tenant> --bundles nsis
```

- `<GUID>` is the Entra **Application (client) ID**, for example `12345678-1234-1234-1234-123456789abc`.
- `<tenant>` is your tenant ID (a GUID) or a domain such as `contoso.onmicrosoft.com`. Use your own
  tenant ID or domain to limit sign-in to your organisation. `organizations`, `common` and
  `consumers` are also accepted, but they allow accounts outside your organisation.
- `--name` is optional. It sets the app name in the window title, top bar, page title, installer
  and menu. Default: `Courier`. Use 1 to 48 letters, digits, spaces, dots, hyphens or underscores.
- `--identifier` is optional. It sets the bundle identifier, for example `com.contoso.mail`.
  Default: `com.waidesoper.courier`. The identifier also sets the per-user data folder, so a
  different identifier keeps settings, sign-in tokens and offline mail separate from standard
  Courier. Use at least two parts with a dot, and only letters, digits and hyphens.
- `--bundles` is optional; without it Tauri builds the installers for the current system. Use
  `deb,appimage` on Ubuntu/Debian, `nsis` on Windows, or `--no-bundle` for the bare app binary.
  Flags after `--` go straight to `tauri build`.

To install beside standard Courier, set both `--name` and `--identifier`. If you change only the
name, the package has the same identifier as standard Courier, so it can replace it and it shares
its settings. If you change only the identifier, the package is still named Courier.

Each organisation build has its own update channel, separate from standard Courier and from other
organisations (see [App updates](#app-updates)). `package:org` prints the channel and feed URL, and
bakes them into the package. To send an update, increase the version in `package.json` and
`src-tauri/tauri.conf.json`, then run the GitHub Actions workflow by hand with the same organisation
values and `release_version` set to the new version.

The Entra app must list this redirect URI under **Authentication → Add a platform → Mobile and
desktop applications**: `http://localhost:53682/callback`, with the delegated Graph permissions
from Settings (or admin consent).

The Entra values are public identifiers, not secrets: anyone can read them from the app. To
change them later, build again with new values. A build without them (plain
`bun run tauri build`) leaves the fields empty for the user to fill.

For Windows installers, use `--bundles nsis`. On Debian or Ubuntu, use `--bundles deb,appimage`.

## 3. Data and security

- Settings, the list of local files and Microsoft sign-in tokens are stored in Courier's per-user
  data folder:
  - Windows: `%APPDATA%\com.waidesoper.courier\state.json`
  - Linux: `~/.local/share/com.waidesoper.courier/state.json`
- On Linux the file is readable by your user only (mode 0600). Tokens are not encrypted with a
  separate operating-system key. Protect your user account and this file.
- PST and OST files are read in place on your computer. Courier does not upload them.
- Offline mail copies are PST files in Courier's `offline` folder. On Linux the folder is readable
  by your user only (mode 0700), and each PST and index file has mode 0600. Like any mailbox file,
  the offline copy is not encrypted at rest; protect your user account and disk.
- Mail HTML is sanitized with DOMPurify before it is shown, and remote images stay blocked until you
  choose to load them.
- External links open in your default browser.

## Develop

```bash
bun install
bun run dev          # Vite dev server only
bun run tauri dev    # Courier window with hot reload
bun run typecheck
bun run build        # build the web assets into dist/
```

The React screens and Microsoft Graph code are shared with the Nextcloud and Chrome versions. The
desktop parts are:

```
src/renderer/src/platform/chrome-shim.ts   Desktop storage, sign-in and local-account routing
src/renderer/src/platform/local-files.ts   File picker, remember/close PST/OST accounts
src-tauri/src/pst.rs                       Read-only PST/OST reader and MAPI field mapping
src-tauri/src/lib.rs                       Tauri commands, state file, worker threads, OAuth helper
src-tauri/tauri.conf.json                  Window, bundle and icon settings
```

Tests write real PST files with `pstsmith` and read them back through Courier's reader. They cover
the reader itself and the offline store (folders, index de-duplication, bodies, categories and
attachments):

```bash
nix develop -c cargo test --manifest-path src-tauri/Cargo.toml
```

On a normal Linux setup without Nix, use `cargo test --manifest-path src-tauri/Cargo.toml` and the
Tauri prerequisites from the Linux build section.

## Known limits

- PST/OST files that you open are read-only. Courier writes only its own offline PST copies.
- Offline mail is an append-only PST snapshot: the newest 500 messages per folder, own mailbox
  only, no read/flag/category updates to items already saved, and no removal of items deleted
  online. Sent, deleted, draft and other writes need a connection. Calendar, contacts and tasks
  are not stored offline.
- Encrypted, password-protected and damaged files are not supported.
- Attachments with an attached message (`message/rfc822` stored as a MAPI message) are listed, but
  only file attachments have bytes to save.
- Recurring appointments are shown as their stored start and end times; Courier does not expand a
  recurrence series.
- Exchange on-premises is not supported for Microsoft 365 accounts; Graph needs Exchange Online.
- Microsoft tokens are stored in the user-only state file, not in Windows Credential Manager or a
  Linux keyring.

## Licence

MIT. The desktop app uses `outlook-pst-ost` (MIT) and Tauri (MIT or Apache-2.0). `pstsmith` (MIT) is
used only to create test files.
