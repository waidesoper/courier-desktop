/**
 * Desktop replacement for the Chrome extension APIs.
 *
 * The React UI and the Graph code still talk through `chrome.runtime.sendMessage` and
 * `chrome.storage`. In the Tauri app this module:
 *
 *  - keeps settings and tokens in Courier's per-user state file (through the Rust backend);
 *  - sends local PST/OST reads to the Rust reader workers;
 *  - runs Microsoft sign-in in the system browser with a loopback callback on localhost.
 */

import { invoke } from '@tauri-apps/api/core'
import type { MailFolder } from '@shared/types'
import { isConnectivityErrorText } from './network'

type RuntimeListener = (
  message: unknown,
  sender: unknown,
  sendResponse: (response?: unknown) => void
) => boolean | void

type StorageArea = {
  get: (keys?: string | string[] | null) => Promise<Record<string, unknown>>
  set: (items: Record<string, unknown>) => Promise<void>
  remove: (keys: string | string[]) => Promise<void>
}

const listeners: RuntimeListener[] = []
export const DESKTOP_REDIRECT_URI = 'http://localhost:53682/callback'

// Replaced at build time by Vite (`define` in vite.config.mts). Empty for a normal build (except
// the name, which falls back to "Courier"); set by `bun run package:org` or by setting
// COURIER_CLIENT_ID, COURIER_TENANT and COURIER_APP_NAME before `bun run build`.
declare const __COURIER_CLIENT_ID__: string
declare const __COURIER_TENANT__: string
declare const __COURIER_APP_NAME__: string

/** The app name shown in the window, header and page title. Branded builds can change it. */
export function appName(): string {
  const name = typeof __COURIER_APP_NAME__ === 'string' ? __COURIER_APP_NAME__.trim() : ''
  return name || 'Courier'
}

/** Entra defaults baked into an organisation package. Not secrets: users can see these values. */
export function serverDefaults(): { clientId: string; tenant: string } {
  const clientId = typeof __COURIER_CLIENT_ID__ === 'string' ? __COURIER_CLIENT_ID__.trim() : ''
  const tenant = typeof __COURIER_TENANT__ === 'string' ? __COURIER_TENANT__.trim() : ''
  return { clientId, tenant }
}

/** The OAuth pop-up callback is not used on desktop; sign-in runs in the system browser. */
export function handleOAuthCallback(): boolean {
  return false
}

function makeDesktopStorage(): StorageArea {
  return {
    async get(keys) {
      if (typeof keys === 'string') {
        const value = await invoke<unknown>('state_get', { key: keys })
        return value === null || value === undefined ? {} : { [keys]: value }
      }
      if (Array.isArray(keys)) {
        const out: Record<string, unknown> = {}
        for (const key of keys) {
          const value = await invoke<unknown>('state_get', { key })
          if (value !== null && value !== undefined) out[key] = value
        }
        return out
      }
      const all = await invoke<Record<string, unknown>>('state_get_all')
      return all ?? {}
    },
    async set(items) {
      for (const [key, value] of Object.entries(items)) {
        await invoke('state_set', { key, value })
      }
    },
    async remove(keys) {
      for (const key of Array.isArray(keys) ? keys : [keys]) {
        await invoke('state_remove', { key })
      }
    }
  }
}

function makeSessionStorage(): StorageArea {
  const PREFIX = 'courier:session:'
  const readOne = (key: string): unknown => {
    try {
      const raw = window.sessionStorage.getItem(PREFIX + key)
      return raw === null ? undefined : JSON.parse(raw)
    } catch {
      return undefined
    }
  }
  return {
    async get(keys) {
      const list = typeof keys === 'string' ? [keys] : Array.isArray(keys) ? keys : []
      const out: Record<string, unknown> = {}
      for (const key of list) {
        const value = readOne(key)
        if (value !== undefined) out[key] = value
      }
      return out
    },
    async set(items) {
      for (const [key, value] of Object.entries(items)) {
        try {
          window.sessionStorage.setItem(PREFIX + key, JSON.stringify(value))
        } catch {
          // Session storage can be full or refused; the value just does not survive.
        }
      }
    },
    async remove(keys) {
      for (const key of Array.isArray(keys) ? keys : [keys]) {
        try {
          window.sessionStorage.removeItem(PREFIX + key)
        } catch {
          // Nothing stored to remove.
        }
      }
    }
  }
}

/** Opens Microsoft's sign-in page in the system browser and waits for the localhost callback. */
function launchWebAuthFlow(options: { url: string; interactive?: boolean }): Promise<string> {
  return invoke<string>('oauth_authorize', { url: options.url })
}

/** Local account ids start with `local:`. */
function isLocalId(value: unknown): value is string {
  return typeof value === 'string' && value.startsWith('local:')
}

function localContextAccount(args: unknown[]): string | null {
  const first = args[0] as { accountId?: unknown } | undefined
  return isLocalId(first?.accountId) ? first.accountId : null
}

const LOCAL_READ_METHODS: Record<string, string> = {
  'mail:folders': 'folders',
  'mail:messages': 'messages',
  'mail:message': 'message',
  'mail:headers': 'headers',
  'mail:thread': 'thread',
  'mail:recipients': 'recipients',
  'mail:attachment': 'attachment',
  'contacts:list': 'contacts',
  'calendar:calendars': 'calendars',
  'calendar:events': 'events',
  'calendar:raw': 'raw_event',
  'tasks:lists': 'task_lists',
  'tasks:list': 'tasks'
}

const LOCAL_READONLY_ERROR =
  'PST/OST files are open read-only in Courier. You can read mail, calendar, contacts and tasks, and save attachments.'

async function localCall(account: string, method: string, payload: Record<string, unknown>): Promise<unknown> {
  return invoke<unknown>('local_call', { account, method, payload })
}

/** Builds the payload the Rust PST reader expects for one read method. */
function localPayload(method: string, args: unknown[]): Record<string, unknown> {
  const query = (args[1] ?? {}) as Record<string, unknown>
  const advanced = query.advanced as Record<string, unknown> | undefined
  const payload: Record<string, unknown> = {}
  switch (method) {
    case 'messages':
      payload.folderId = query.folderId
      payload.search = query.search
      payload.advanced = advanced
      payload.nextLink = query.nextLink
      payload.top = query.top
      break
    case 'message':
    case 'headers':
      payload.id = args[1]
      break
    case 'thread':
      payload.conversationId = args[1]
      break
    case 'attachment':
      payload.messageId = args[1]
      payload.attachmentId = args[2]
      break
    case 'events':
      payload.start = args[1]
      payload.end = args[2]
      break
    case 'raw_event':
      payload.id = args[1]
      break
    default:
      break
  }
  return payload
}

async function callLocalAccount(channel: string, args: unknown[], account: string): Promise<unknown> {
  if (channel === 'mail:markRead' || channel === 'notify:seen') return undefined
  if (channel === 'mail:categories') return []
  if (channel === 'mail:send' || channel === 'mail:sendDraft' || channel === 'mail:saveDraft') {
    throw new Error('Sending from a PST/OST file is not supported. Sign in with Microsoft 365 to send mail.')
  }
  const method = LOCAL_READ_METHODS[channel]
  if (!method) {
    throw new Error(LOCAL_READONLY_ERROR)
  }
  return localCall(account, method, localPayload(method, args))
}

// ---------------------------------------------------------------------------------------------
// Offline mail for Microsoft 365 accounts. Courier reads the account's PST copy when the user asks
// for offline reading, or when a Graph call fails because Microsoft 365 cannot be reached.
// ---------------------------------------------------------------------------------------------

type ChannelResult = { ok: boolean; data?: unknown; error?: { message: string; code?: string } }

type OfflineAccountInfo = {
  id: string
  address: string
  offlinePath: string
  offlineOnly: boolean
}

const OFFLINE_MAIL_CHANNELS = new Set([
  'mail:folders',
  'mail:messages',
  'mail:message',
  'mail:headers',
  'mail:thread',
  'mail:recipients',
  'mail:attachment',
  'mail:markRead',
  'mail:categories'
])

const OFFLINE_WRITE_CHANNELS = new Set([
  'mail:send',
  'mail:sendDraft',
  'mail:saveDraft',
  'mail:discard',
  'mail:attach',
  'mail:uploadSession',
  'mail:uploadChunk',
  'mail:delete',
  'mail:move',
  'mail:setFlag',
  'mail:setCategories'
])

function offlineWriteError(account: OfflineAccountInfo): string {
  return `You are reading the offline copy of ${account.address}. Sending or changing mail needs a connection to Microsoft 365. Turn off “Use the offline copy for mail” in Settings, or try again when you are online.`
}

function microsoftContextAccount(args: unknown[]): string | null {
  const first = args[0] as { accountId?: unknown } | undefined
  const id = first?.accountId
  return typeof id === 'string' && id && !id.startsWith('local:') ? id : null
}

async function offlineAccountFor(accountId: string): Promise<OfflineAccountInfo | null> {
  try {
    const config = await invoke<{ accounts?: unknown[] } | null>('state_get', { key: 'config' })
    const accounts = Array.isArray(config?.accounts) ? config.accounts : []
    for (const raw of accounts) {
      const item = raw as {
        id?: unknown
        address?: unknown
        kind?: unknown
        offlinePath?: unknown
        offlineOnly?: unknown
      }
      if (item?.id === accountId && item.kind !== 'local' && typeof item.offlinePath === 'string' && item.offlinePath) {
        return {
          id: accountId,
          address: typeof item.address === 'string' ? item.address : '',
          offlinePath: item.offlinePath,
          offlineOnly: item.offlineOnly === true
        }
      }
    }
    return null
  } catch {
    return null
  }
}

const pstFolderCache = new Map<string, { at: number; folders: MailFolder[] }>()
const translatedFolders = new Map<string, { at: number; id: string }>()

async function pstFoldersFor(accountId: string): Promise<MailFolder[]> {
  const cached = pstFolderCache.get(accountId)
  if (cached && Date.now() - cached.at < 30_000) return cached.folders
  const folders = (await localCall(`offline:${accountId}`, 'folders', {})) as MailFolder[]
  const list = Array.isArray(folders) ? folders : []
  pstFolderCache.set(accountId, { at: Date.now(), folders: list })
  return list
}

/** Maps a Graph folder id to the id the PST reader uses for the same folder. */
async function offlineFolderId(account: OfflineAccountInfo, folderId: string): Promise<string> {
  try {
    const folders = await pstFoldersFor(account.id)
    if (folders.some((folder) => folder.id === folderId)) return folderId
    const key = `${account.id}|${folderId}`
    const cached = translatedFolders.get(key)
    if (cached && Date.now() - cached.at < 300_000) return cached.id
    let resolved: string | null = null
    try {
      resolved = await invoke<string | null>('offline_resolve_folder', {
        accountId: account.id,
        graphFolderId: folderId
      })
    } catch {
      resolved = null
    }
    if (!resolved) {
      resolved = folders.find((folder) => folder.wellKnown === 'inbox')?.id ?? folders[0]?.id ?? folderId
    }
    translatedFolders.set(key, { at: Date.now(), id: resolved })
    return resolved
  } catch {
    return folderId
  }
}

async function offlinePayload(
  method: string,
  args: unknown[],
  account: OfflineAccountInfo
): Promise<Record<string, unknown>> {
  const payload = localPayload(method, args)
  if (method === 'messages' && typeof payload.folderId === 'string' && payload.folderId) {
    payload.folderId = await offlineFolderId(account, payload.folderId)
  }
  return payload
}

async function callOfflineAccount(
  channel: string,
  args: unknown[],
  account: OfflineAccountInfo
): Promise<ChannelResult> {
  if (channel === 'mail:markRead' || channel === 'notify:seen') return { ok: true, data: undefined }
  if (channel === 'mail:categories') return { ok: true, data: [] }
  const method = LOCAL_READ_METHODS[channel]
  if (!method) {
    return { ok: false, error: { message: offlineWriteError(account) } }
  }
  try {
    const payload = await offlinePayload(method, args, account)
    const data = await localCall(`offline:${account.id}`, method, payload)
    return { ok: true, data }
  } catch (error) {
    let message = errorText(error)
    if (/not open|does not exist/i.test(message)) {
      message = 'The offline mail file is not open. Open Settings and sync this account again.'
    }
    return { ok: false, error: { message } }
  }
}

/** Runs a channel that the in-page Graph handlers did not take. */
async function callDesktop(channel: string, args: unknown[]): Promise<unknown> {
  const account = localContextAccount(args)
  if (account) return callLocalAccount(channel, args, account)
  if (channel === 'auth:redirectUri') return DESKTOP_REDIRECT_URI
  throw new Error(`Courier does not support “${channel}” in the desktop app.`)
}

function errorText(error: unknown): string {
  if (error instanceof Error) return error.message
  return String(error)
}

function sendToListeners(message: unknown): Promise<{ handled: boolean; response?: unknown }> {
  return new Promise((resolve) => {
    let answered = false
    const sendResponse = (response?: unknown): void => {
      if (answered) return
      answered = true
      resolve({ handled: true, response })
    }
    for (const listener of [...listeners]) {
      try {
        const keepOpen = listener(message, {}, sendResponse)
        if (keepOpen === true) return
      } catch (error) {
        sendResponse({ ok: false, error: { message: errorText(error) } })
        return
      }
    }
    if (!answered) resolve({ handled: false })
  })
}

async function sendMessage(message: unknown): Promise<unknown> {
  const request = message as { channel?: string; args?: unknown[] } | undefined
  const args = request?.args ?? []
  const channel = request?.channel
  // A local PST/OST account must never reach the Microsoft Graph handlers, even when the
  // channel name is the same one Graph uses.
  const localAccount = localContextAccount(args)
  if (channel && (localAccount || channel.startsWith('local:'))) {
    try {
      const data = localAccount ? await callLocalAccount(channel, args, localAccount) : await callDesktop(channel, args)
      return { ok: true, data }
    } catch (error) {
      return { ok: false, error: { message: errorText(error) } }
    }
  }

  // A Microsoft 365 account with an offline copy can read mail from that copy.
  const microsoftAccount = channel ? microsoftContextAccount(args) : null
  const offline = microsoftAccount ? await offlineAccountFor(microsoftAccount) : null
  if (offline && channel && offline.offlineOnly) {
    if (OFFLINE_MAIL_CHANNELS.has(channel)) return await callOfflineAccount(channel, args, offline)
    if (OFFLINE_WRITE_CHANNELS.has(channel)) return { ok: false, error: { message: offlineWriteError(offline) } }
  }

  const inPage = await sendToListeners(message)
  if (inPage.handled) {
    const response = inPage.response as ChannelResult | undefined
    // When Microsoft 365 cannot be reached, read mail from the offline copy instead.
    if (
      response &&
      response.ok === false &&
      channel &&
      offline &&
      isConnectivityErrorText(response.error?.message ?? '')
    ) {
      if (OFFLINE_MAIL_CHANNELS.has(channel)) return await callOfflineAccount(channel, args, offline)
      if (OFFLINE_WRITE_CHANNELS.has(channel)) return { ok: false, error: { message: offlineWriteError(offline) } }
    }
    return inPage.response
  }
  if (!channel) return undefined
  try {
    const data = await callDesktop(channel, args)
    return { ok: true, data }
  } catch (error) {
    return { ok: false, error: { message: errorText(error) } }
  }
}

/** Installs the `chrome` object the extension code expects. Call once before the app starts. */
export function installChromeShim(): void {
  const local = makeDesktopStorage()
  const session = makeSessionStorage()
  const shim = {
    runtime: {
      id: 'courier-desktop',
      getURL: (path: string) => new URL(path, 'http://localhost:1420/').href,
      sendMessage,
      onMessage: {
        addListener: (listener: RuntimeListener) => {
          if (!listeners.includes(listener)) listeners.push(listener)
        },
        removeListener: (listener: RuntimeListener) => {
          const index = listeners.indexOf(listener)
          if (index >= 0) listeners.splice(index, 1)
        }
      }
    },
    storage: { local, session },
    identity: {
      getRedirectURL: () => DESKTOP_REDIRECT_URI,
      launchWebAuthFlow
    },
    tabs: {
      create: async (options: { url?: string }) => {
        if (options.url) await invoke('open_external', { url: options.url })
        return {}
      }
    },
    permissions: {
      contains: async () => true,
      request: async () => true
    }
  }
  ;(globalThis as unknown as { chrome: unknown }).chrome = shim
}
