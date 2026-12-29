#!/usr/bin/env bun
/**
 * Builds a Courier package for one organisation, with the Entra application (client) ID, tenant and
 * optional app name and bundle identifier set. Users do not have to type the app ID or tenant.
 *
 * Usage:
 *   bun run package:org -- --client-id <GUID> --tenant <tenant-id-or-domain>
 *       [--name <app name>] [--identifier <bundle id>] [--bundles deb,appimage] [--no-bundle]
 *
 * The values can also come from COURIER_CLIENT_ID, COURIER_TENANT, COURIER_APP_NAME and
 * COURIER_IDENTIFIER. Extra flags after `--` are passed to `tauri build`.
 *
 * Every organisation build uses its own update channel (org-<identifier>, or org-<client id> when
 * the default identifier is kept), so it never receives standard Courier or other organisation
 * updates.
 */

import { spawnSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

const GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/
const DEFAULT_NAME = 'Courier'
const DEFAULT_IDENTIFIER = 'com.waidesoper.courier'
const UPDATE_DOWNLOAD_BASE = 'https://github.com/waidesoper/courier-desktop/releases/download'
const APP_NAME = /^[A-Za-z0-9][A-Za-z0-9 ._-]*$/
const BUNDLE_ID = /^[A-Za-z0-9][A-Za-z0-9-]*(\.[A-Za-z0-9][A-Za-z0-9-]*)+$/

const USAGE = `Build a Courier package for your organisation.

Usage:
  bun run package:org -- --client-id <GUID> --tenant <tenant> [options] [-- <tauri build flags>]

Required:
  --client-id <GUID>     Entra application (client) ID (or COURIER_CLIENT_ID)
  --tenant <value>       Entra tenant ID (GUID) or domain, for example contoso.onmicrosoft.com
                         (or COURIER_TENANT)

Optional:
  --name <name>          App name shown in the window, header, page title and installer
                         (default: Courier; or COURIER_APP_NAME)
  --identifier <id>      Bundle identifier, for example com.contoso.courier (default:
                         ${DEFAULT_IDENTIFIER}; or COURIER_IDENTIFIER). A different identifier
                         keeps this package's settings and offline mail separate from
                         standard Courier.
  --bundles <list>       Tauri bundle list for this system, for example deb,appimage or nsis
  --no-bundle            Build the app binary only, without installers
  --help                 Show this help

To install beside the standard Courier, set both --name and --identifier.
Each organisation build uses its own update channel, separate from standard Courier and from
other organisations. Updates are read from that channel's latest.json in GitHub Releases.
The Entra app must list this exact redirect URI under Authentication -> Add a platform ->
Mobile and desktop applications:  http://localhost:53682/callback

Example:
  bun run package:org -- --client-id 12345678-1234-1234-1234-123456789abc \\
    --tenant contoso.onmicrosoft.com --name "Contoso Mail" --identifier com.contoso.mail`

function fail(message) {
  console.error(`Error: ${message}\n`)
  console.error(USAGE)
  process.exit(1)
}

let clientId = process.env.COURIER_CLIENT_ID ?? ''
let tenant = process.env.COURIER_TENANT ?? ''
let appName = process.env.COURIER_APP_NAME ?? ''
let identifier = process.env.COURIER_IDENTIFIER ?? ''
let noBundle = false
const tauriArgs = []

const args = process.argv.slice(2)
for (let index = 0; index < args.length; index += 1) {
  const arg = args[index]
  if (arg === '--') {
    tauriArgs.push(...args.slice(index + 1))
    break
  }
  if (arg === '--help' || arg === '-h') {
    console.log(USAGE)
    process.exit(0)
  }
  if (arg === '--client-id') {
    clientId = args[++index] ?? ''
    continue
  }
  if (arg.startsWith('--client-id=')) {
    clientId = arg.slice('--client-id='.length)
    continue
  }
  if (arg === '--tenant') {
    tenant = args[++index] ?? ''
    continue
  }
  if (arg.startsWith('--tenant=')) {
    tenant = arg.slice('--tenant='.length)
    continue
  }
  if (arg === '--name') {
    appName = args[++index] ?? ''
    continue
  }
  if (arg.startsWith('--name=')) {
    appName = arg.slice('--name='.length)
    continue
  }
  if (arg === '--identifier') {
    identifier = args[++index] ?? ''
    continue
  }
  if (arg.startsWith('--identifier=')) {
    identifier = arg.slice('--identifier='.length)
    continue
  }
  if (arg === '--bundles') {
    tauriArgs.push('--bundles', args[++index] ?? '')
    continue
  }
  if (arg.startsWith('--bundles=')) {
    tauriArgs.push('--bundles', arg.slice('--bundles='.length))
    continue
  }
  if (arg === '--no-bundle') {
    noBundle = true
    continue
  }
  fail(`Unknown option: ${arg}`)
}

clientId = clientId.trim()
tenant = tenant.trim()
appName = appName.trim() || DEFAULT_NAME
identifier = identifier.trim() || DEFAULT_IDENTIFIER

if (!clientId) fail('Set --client-id <GUID>, or COURIER_CLIENT_ID.')
if (!tenant) fail('Set --tenant <tenant ID or domain>, or COURIER_TENANT.')
if (!GUID.test(clientId)) {
  fail('The app (client) ID must be a GUID, for example 12345678-1234-1234-1234-123456789abc.')
}
const alias = ['organizations', 'common', 'consumers'].includes(tenant.toLowerCase())
const domain = /^[A-Za-z0-9](?:[A-Za-z0-9.-]*[A-Za-z0-9])?$/.test(tenant) && tenant.includes('.')
if (!GUID.test(tenant) && !domain && !alias) {
  fail('The tenant must be a tenant ID (GUID), a domain such as contoso.onmicrosoft.com, or organizations, common or consumers.')
}
if (appName.length > 48 || !APP_NAME.test(appName)) {
  fail('The app name must be 1 to 48 characters and use only letters, digits, spaces, dots, hyphens and underscores.')
}
if (!BUNDLE_ID.test(identifier) || identifier.length > 255) {
  fail('The bundle identifier must have at least two parts with a dot, for example com.contoso.courier. Use only letters, digits and hyphens in each part.')
}
if (/\.app$/i.test(identifier)) {
  fail('The bundle identifier must not end with .app.')
}

const customName = appName !== DEFAULT_NAME
const customIdentifier = identifier !== DEFAULT_IDENTIFIER
// The channel is matched by the release workflow. A side-by-side build is keyed by its bundle
// identifier; an org build that keeps the default identifier is keyed by its Entra client ID so
// it still never shares the standard Courier update channel.
const updateKey = customIdentifier ? identifier.toLowerCase() : clientId.toLowerCase()
const updateChannel = `org-${updateKey}`
const updateEndpoint = `${UPDATE_DOWNLOAD_BASE}/update-${updateChannel}/latest.json`

const buildArgs = ['run', 'tauri', 'build']
if (noBundle) buildArgs.push('--no-bundle')
// Tauri merges this file over src-tauri/tauri.conf.json: productName sets the app and installer
// name, identifier sets the bundle ID and the per-user data folder, and the updater endpoint
// points at this organisation's own update channel.
const tempDir = mkdtempSync(join(tmpdir(), 'courier-org-'))
const configPath = join(tempDir, 'tauri.org.conf.json')
writeFileSync(
  configPath,
  JSON.stringify(
    {
      productName: appName,
      identifier,
      plugins: { updater: { endpoints: [updateEndpoint] } }
    },
    null,
    2
  )
)
buildArgs.push('--config', configPath)
buildArgs.push(...tauriArgs)

console.log('Packaging Courier for your organisation:')
console.log(`  App name:        ${appName}`)
console.log(`  Bundle ID:       ${identifier}`)
console.log(`  App (client) ID: ${clientId}`)
console.log(`  Tenant:          ${tenant}`)
console.log(`  Update channel:  ${updateChannel}`)
console.log(`  Update feed:     ${updateEndpoint}`)
if (alias) {
  console.log('  Note: this tenant lets any work or school account sign in. Use your tenant ID or domain to limit it to your organisation.')
}
if (customName && !customIdentifier) {
  console.log(`  Note: the bundle ID is still ${DEFAULT_IDENTIFIER}. This package replaces standard Courier and shares its settings. It still uses its own update channel. Set --identifier to install beside it.`)
}
if (customIdentifier && !customName) {
  console.log('  Note: the app name is still Courier. Set --name so you can tell both apps apart.')
}
if (customIdentifier) {
  console.log('  Settings and offline mail for this package are kept in a separate folder from standard Courier.')
}
console.log('')

const result = spawnSync(process.execPath, buildArgs, {
  stdio: 'inherit',
  env: { ...process.env, COURIER_CLIENT_ID: clientId, COURIER_TENANT: tenant, COURIER_APP_NAME: appName }
})
rmSync(tempDir, { recursive: true, force: true })

if (result.error) {
  console.error(`Could not start the build: ${result.error.message}`)
  process.exit(1)
}
process.exit(result.status ?? 1)
