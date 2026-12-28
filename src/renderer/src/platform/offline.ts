/**
 * Offline mail for Microsoft 365 accounts.
 *
 * Sync reads folders and the newest messages from Microsoft Graph and writes them into a local
 * Unicode PST file in Courier's data folder. Courier then reads that file with the normal PST
 * reader. The sidecar index remembers which Graph messages are already saved, so each sync only
 * appends new mail.
 */

import { invoke } from '@tauri-apps/api/core'
import type { AccountConfig, AppConfig, MailFolder } from '@shared/types'
import { accessTokenFor } from '../../../background/auth'
import { loadConfig, loadTokens, saveTokens, updateAccount } from '../../../background/config'
import { Graph, GraphError, listFolders, mailboxBase } from '../../../background/graph'
import { isConnectivityError } from './network'

export const OFFLINE_LIMIT_PER_FOLDER = 500
export const OFFLINE_PAGE_SIZE = 100

const DETAIL_CONCURRENCY = 4
const APPEND_BATCH = 10
const MAX_ATTACHMENT_BYTES = 20 * 1024 * 1024
const MAX_ATTACHMENT_TOTAL = 25 * 1024 * 1024

export type OfflineSummary = {
  accountId: string
  path: string
  exists: boolean
  sizeBytes: number
  lastSync: string | null
  messageCount: number
  folderCount: number
}

export type OfflineState = OfflineSummary & {
  messages: Record<string, { changeKey: string; folderPath: string[]; syncedAt: string }>
}

export type OfflineProgress = {
  phase: 'folders' | 'listing' | 'fetching' | 'saving' | 'finishing'
  folder: string
  done: number
  total: number
  appended: number
  skipped: number
}

export type OfflineSyncResult = {
  appended: number
  skipped: number
  stale: number
  failed: number
  folders: number
  warnings: string[]
  summary: OfflineSummary
  config: AppConfig
}

type OfflineAttachmentInput = {
  name: string
  contentType: string
  contentBase64: string
  isInline: boolean
}

type OfflineMessageInput = {
  graphId: string
  changeKey: string
  folderPath: string[]
  subject: string
  from: { name: string; address: string }
  to: Array<{ name: string; address: string }>
  cc: Array<{ name: string; address: string }>
  bcc: Array<{ name: string; address: string }>
  receivedDateTime: string
  sentDateTime: string | null
  isRead: boolean
  isDraft: boolean
  importance: string
  categories: string[]
  bodyText: string
  bodyHtml: string
  internetMessageId: string
  attachments: OfflineAttachmentInput[]
}

type GraphListMessage = {
  id: string
  changeKey?: string
  receivedDateTime?: string
  subject?: string
  isRead?: boolean
  hasAttachments?: boolean
  internetMessageId?: string
}

type GraphAddressHolder = { emailAddress?: { name?: string; address?: string } }

type GraphAttachment = {
  '@odata.type'?: string
  id: string
  name?: string
  contentType?: string
  size?: number
  isInline?: boolean
}

type GraphAttachmentFull = GraphAttachment & {
  contentId?: string
  contentBytes?: string
}

type GraphDetail = GraphListMessage & {
  from?: GraphAddressHolder
  toRecipients?: GraphAddressHolder[]
  ccRecipients?: GraphAddressHolder[]
  bccRecipients?: GraphAddressHolder[]
  sentDateTime?: string
  isDraft?: boolean
  importance?: string
  categories?: string[]
  body?: { contentType?: string; content?: string }
  attachments?: GraphAttachment[]
}

const enc = encodeURIComponent

function toAddress(value: GraphAddressHolder | undefined): { name: string; address: string } {
  return {
    name: value?.emailAddress?.name ?? '',
    address: value?.emailAddress?.address ?? ''
  }
}

function toAddressList(value: GraphAddressHolder[] | undefined): Array<{ name: string; address: string }> {
  return Array.isArray(value) ? value.map(toAddress) : []
}

function contentIdKey(value: string): string {
  return value.trim().replace(/^<|>$/g, '').toLowerCase()
}

function referencedContentIds(html: string): Set<string> {
  const ids = new Set<string>()
  const pattern = /cid:([^"'\s)>]+)/gi
  let match: RegExpExecArray | null
  while ((match = pattern.exec(html))) {
    const raw = match[1]
    if (!raw) continue
    try {
      ids.add(contentIdKey(decodeURIComponent(raw)))
    } catch {
      ids.add(contentIdKey(raw))
    }
  }
  return ids
}

function replaceCidImages(html: string, images: Map<string, string>): string {
  if (!images.size) return html
  return html.replace(/cid:([^"'\s)>]+)/gi, (match, raw: string) => {
    let decoded = raw
    try {
      decoded = decodeURIComponent(raw)
    } catch {
      // Keep the raw form when the cid is not valid percent-encoding.
    }
    return images.get(contentIdKey(decoded)) ?? match
  })
}

function plainTextFromHtml(html: string): string {
  try {
    const doc = new DOMParser().parseFromString(html, 'text/html')
    return (doc.body.textContent ?? '').replace(/\s+/g, ' ').trim()
  } catch {
    return html.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim()
  }
}

export async function getOfflineSummary(accountId: string): Promise<OfflineSummary> {
  return invoke<OfflineSummary>('offline_summary', { accountId })
}

export async function getOfflineState(accountId: string): Promise<OfflineState> {
  return invoke<OfflineState>('offline_state', { accountId })
}

async function restoreWorker(workerKey: string, path: string): Promise<void> {
  const result = await invoke<{
    reopened?: string[]
    failed?: Array<{ account: string; error: string }>
  }>('local_restore', { accounts: [{ account: workerKey, path }] })
  const failure = result?.failed?.[0]
  if (failure) throw new Error(failure.error)
  if (!(result?.reopened ?? []).includes(workerKey)) {
    throw new Error('The offline mail file could not be opened.')
  }
}

/** Opens the PST reader for an account's offline copy. */
export async function openOfflineReader(accountId: string, path: string): Promise<void> {
  await restoreWorker(`offline:${accountId}`, path)
}

/** Closes and opens the reader again, so new folders and messages are visible. */
export async function reloadOfflineReader(accountId: string, path: string): Promise<void> {
  await invoke('local_close', { account: `offline:${accountId}` }).catch(() => undefined)
  await restoreWorker(`offline:${accountId}`, path)
}

/** Turns "use the offline copy" on or off for one Microsoft 365 account. */
export async function setAccountOfflineOnly(accountId: string, enabled: boolean): Promise<AppConfig> {
  if (!enabled) {
    return updateAccount(accountId, { offlineOnly: false })
  }
  const config = await loadConfig()
  const account = config.accounts.find((item) => item.id === accountId)
  if (!account || account.kind === 'local') {
    throw new Error('Only a Microsoft 365 account has an offline copy.')
  }
  const summary = await getOfflineSummary(accountId)
  if (!summary.exists) {
    throw new Error('Sync this account first: there is no offline copy yet.')
  }
  await restoreWorker(`offline:${accountId}`, summary.path)
  return updateAccount(accountId, { offlineOnly: true, offlinePath: summary.path })
}

function folderPathFor(folder: MailFolder, byId: Map<string, MailFolder>): string[] {
  const names: string[] = []
  const seen = new Set<string>()
  let current: MailFolder | undefined = folder
  while (current && !seen.has(current.id) && names.length < 32) {
    seen.add(current.id)
    names.push(current.displayName.trim() || 'Folder')
    current = current.parentFolderId ? byId.get(current.parentFolderId) : undefined
  }
  return names.reverse()
}

/** Fetches one message with its bodies and file attachments, ready for the PST writer. */
async function fetchOfflineMessage(
  g: Graph,
  base: string,
  item: GraphListMessage,
  folderPath: string[],
  warnings: string[]
): Promise<OfflineMessageInput | null> {
  const select =
    'id,changeKey,subject,from,toRecipients,ccRecipients,bccRecipients,receivedDateTime,sentDateTime,isRead,isDraft,importance,categories,body,internetMessageId'
  const expand = 'attachments($select=id,name,contentType,size,isInline)'
  let detail: GraphDetail
  try {
    detail = await g.request<GraphDetail>(
      `${base}/messages/${enc(item.id)}?$select=${select}&$expand=${expand}`
    )
  } catch (error) {
    // A message deleted between the list and this read is simply skipped.
    if (error instanceof GraphError && (error.status === 404 || error.status === 410)) return null
    throw error
  }

  const isHtml = detail.body?.contentType?.toLowerCase() === 'html'
  let html = isHtml ? (detail.body?.content ?? '') : ''
  const plain = detail.body?.contentType?.toLowerCase() === 'text' ? (detail.body?.content ?? '') : ''

  const attachments: OfflineAttachmentInput[] = []
  const images = new Map<string, string>()
  const wantedCids = isHtml ? referencedContentIds(html) : new Set<string>()
  let attachmentBytes = 0

  for (const attachment of detail.attachments ?? []) {
    const type = attachment['@odata.type']
    if (type && type !== '#microsoft.graph.fileAttachment') continue
    const size = attachment.size ?? 0
    const name = attachment.name?.trim() || 'attachment'
    if (size > MAX_ATTACHMENT_BYTES) {
      warnings.push(`Skipped attachment “${name}”: it is larger than 20 MB.`)
      continue
    }
    if (attachmentBytes + size > MAX_ATTACHMENT_TOTAL) {
      warnings.push(`Skipped attachment “${name}”: the message attachments are larger than 25 MB.`)
      continue
    }
    let full: GraphAttachmentFull
    try {
      full = await g.request<GraphAttachmentFull>(
        `${base}/messages/${enc(detail.id)}/attachments/${enc(attachment.id)}?$select=id,name,contentType,size,isInline,contentId,contentBytes`
      )
    } catch (error) {
      if (error instanceof GraphError && (error.status === 401 || error.status === 403)) throw error
      if (isConnectivityError(error)) throw error
      warnings.push(`Could not read attachment “${name}”.`)
      continue
    }
    if (!full.contentBytes) {
      warnings.push(`Skipped attachment “${name}”: it has no downloadable content.`)
      continue
    }
    const contentType = full.contentType || attachment.contentType || 'application/octet-stream'
    attachmentBytes += size
    attachments.push({
      name,
      contentType,
      contentBase64: full.contentBytes,
      isInline: full.isInline ?? attachment.isInline ?? false
    })
    if (full.contentId && wantedCids.size) {
      const key = contentIdKey(full.contentId)
      if (wantedCids.has(key) && !images.has(key)) {
        images.set(key, `data:${contentType};base64,${full.contentBytes}`)
      }
    }
  }
  if (images.size) html = replaceCidImages(html, images)

  const text = plain || (html ? plainTextFromHtml(html) : '') || detail.subject || '(no content)'
  return {
    graphId: detail.id,
    changeKey: detail.changeKey ?? item.changeKey ?? '',
    folderPath,
    subject: detail.subject ?? '',
    from: toAddress(detail.from),
    to: toAddressList(detail.toRecipients),
    cc: toAddressList(detail.ccRecipients),
    bcc: toAddressList(detail.bccRecipients),
    receivedDateTime: detail.receivedDateTime ?? item.receivedDateTime ?? new Date().toISOString(),
    sentDateTime: detail.sentDateTime ?? null,
    isRead: detail.isRead ?? item.isRead ?? true,
    isDraft: detail.isDraft === true,
    importance: detail.importance === 'low' || detail.importance === 'high' ? detail.importance : 'normal',
    categories: (detail.categories ?? []).filter((name) => typeof name === 'string' && name.trim()),
    bodyText: text,
    bodyHtml: isHtml ? html : '',
    internetMessageId: detail.internetMessageId ?? item.internetMessageId ?? '',
    attachments
  }
}

/**
 * Syncs the newest mail of every mail folder into the account's offline PST. Resolves with a
 * summary of what changed. An error stops the sync; mail already saved stays in the PST.
 */
export async function syncMailOffline(
  accountId: string,
  onProgress?: (progress: OfflineProgress) => void
): Promise<OfflineSyncResult> {
  const config = await loadConfig()
  const account = config.accounts.find((item) => item.id === accountId)
  if (!account || account.kind === 'local') {
    throw new Error('Pick a Microsoft 365 account to sync.')
  }
  const stored = await loadTokens(accountId)
  if (!stored) {
    throw new Error('Sign in to Microsoft 365 again: no stored session was found for this account.')
  }
  let accessToken: string
  try {
    const session = await accessTokenFor(stored)
    accessToken = session.accessToken
    if (session.tokens !== stored) await saveTokens(session.tokens)
  } catch (error) {
    if (isConnectivityError(error)) {
      throw new Error('Could not reach Microsoft 365. Check your internet connection and try again.')
    }
    throw error
  }
  const g = new Graph(() => Promise.resolve(accessToken))
  const base = mailboxBase('')

  onProgress?.({ phase: 'folders', folder: '', done: 0, total: 0, appended: 0, skipped: 0 })
  const folders = await listFolders(g, '/me', `${accountId}|offline`, true)
  const byId = new Map(folders.map((folder) => [folder.id, folder]))

  const skippedAliases = new Set(['conversationhistory', 'scheduled', 'outbox'])
  const nonMailName = /^(calendar|contacts|tasks|notes|journal|rss feeds|sync issues|conversation history|quick contacts)$/i
  const targets = folders.filter(
    (folder) =>
      !(folder.wellKnown && skippedAliases.has(folder.wellKnown)) && !nonMailName.test(folder.displayName.trim())
  )
  const folderRecords: Record<string, { path: string[]; wellKnown: string | null }> = {}
  for (const folder of folders) {
    folderRecords[folder.id] = { path: folderPathFor(folder, byId), wellKnown: folder.wellKnown }
  }
  await invoke('offline_set_folders', { accountId, folders: folderRecords })

  const state = await getOfflineState(accountId)
  const path = state.path
  if (account.offlinePath !== path) {
    await updateAccount(accountId, { offlinePath: path })
  }
  const known = new Map<string, string>()
  for (const [id, entry] of Object.entries(state.messages)) known.set(id, entry.changeKey)

  const displayName = account.displayName || account.address || 'Offline mail'
  let appended = 0
  let skipped = 0
  let stale = 0
  let failed = 0
  const warnings: string[] = []

  for (let folderIndex = 0; folderIndex < targets.length; folderIndex += 1) {
    const folder = targets[folderIndex]!
    const folderPath = folderPathFor(folder, byId)
    const folderName = folderPath.join(' / ')
    onProgress?.({
      phase: 'listing',
      folder: folderName,
      done: folderIndex,
      total: targets.length,
      appended,
      skipped
    })

    const listed: GraphListMessage[] = []
    let requestPath: string | null =
      `/me/mailFolders/${enc(folder.id)}/messages?$top=${OFFLINE_PAGE_SIZE}` +
      `&$select=id,changeKey,receivedDateTime,subject,isRead,hasAttachments,internetMessageId` +
      `&$orderby=receivedDateTime desc`
    while (requestPath && listed.length < OFFLINE_LIMIT_PER_FOLDER) {
      const page: { value?: GraphListMessage[]; '@odata.nextLink'?: string } = await g.request(requestPath)
      listed.push(...(page.value ?? []))
      requestPath = page['@odata.nextLink'] ?? null
    }

    const pending: GraphListMessage[] = []
    for (const item of listed.slice(0, OFFLINE_LIMIT_PER_FOLDER)) {
      if (!item?.id) continue
      const prior = known.get(item.id)
      if (prior !== undefined) {
        if (prior === (item.changeKey ?? '')) skipped += 1
        else stale += 1
        continue
      }
      pending.push(item)
    }

    for (let start = 0; start < pending.length; start += APPEND_BATCH) {
      const chunk = pending.slice(start, start + APPEND_BATCH)
      onProgress?.({
        phase: 'fetching',
        folder: folderName,
        done: start,
        total: pending.length,
        appended,
        skipped
      })
      const built: OfflineMessageInput[] = []
      for (let offset = 0; offset < chunk.length; offset += DETAIL_CONCURRENCY) {
        const group = chunk.slice(offset, offset + DETAIL_CONCURRENCY)
        const results = await Promise.allSettled(
          group.map((item) => fetchOfflineMessage(g, base, item, folderPath, warnings))
        )
        for (let index = 0; index < results.length; index += 1) {
          const result = results[index]!
          if (result.status === 'fulfilled') {
            if (result.value) built.push(result.value)
            else failed += 1
          } else {
            const reason = result.reason
            if ((reason instanceof GraphError && (reason.status === 401 || reason.status === 403)) || isConnectivityError(reason)) {
              throw reason
            }
            failed += 1
            const subject = group[index]?.subject?.trim() || 'a message'
            warnings.push(`Could not read “${subject}”.`)
          }
        }
      }
      if (!built.length) continue
      onProgress?.({
        phase: 'saving',
        folder: folderName,
        done: Math.min(start + chunk.length, pending.length),
        total: pending.length,
        appended,
        skipped
      })
      const saved = await invoke<{ path: string; appended: number; skipped: number }>('offline_append', {
        accountId,
        displayName,
        messages: built
      })
      appended += saved.appended
      skipped += saved.skipped
      for (const message of built) known.set(message.graphId, message.changeKey)
      onProgress?.({
        phase: 'saving',
        folder: folderName,
        done: Math.min(start + chunk.length, pending.length),
        total: pending.length,
        appended,
        skipped
      })
    }
    onProgress?.({
      phase: 'listing',
      folder: folderName,
      done: folderIndex + 1,
      total: targets.length,
      appended,
      skipped
    })
  }

  onProgress?.({ phase: 'finishing', folder: '', done: 0, total: 0, appended, skipped })
  const summary = await invoke<OfflineSummary>('offline_mark_synced', { accountId })
  await reloadOfflineReader(accountId, summary.path)
  const nextConfig = await loadConfig()
  return {
    appended,
    skipped,
    stale,
    failed,
    folders: targets.length,
    warnings: [...new Set(warnings)].slice(0, 6),
    summary,
    config: nextConfig
  }
}
