/**
 * Opening, restoring and closing local Outlook PST/OST files. The heavy parsing lives in Rust;
 * these helpers only pick files and keep the account list in Courier's config.
 */

import { invoke } from '@tauri-apps/api/core'
import { open as openDialog } from '@tauri-apps/plugin-dialog'
import { addLocalAccountFile, loadConfig, removeAccount, saveConfig } from '../../../background/config'

type LocalOpenInfo = {
  id: string
  name: string
  path: string
  format: string
}

/** Opens the native file picker, then opens the chosen PST/OST file as a local account. */
export async function openLocalFileFromDialog(): Promise<Awaited<ReturnType<typeof loadConfig>> | null> {
  const selected = await openDialog({
    multiple: false,
    directory: false,
    title: 'Open an Outlook PST or OST file',
    filters: [{ name: 'Outlook data files (PST, OST)', extensions: ['pst', 'ost'] }]
  })
  if (!selected || Array.isArray(selected)) return null

  const config = await loadConfig()
  const existing = config.accounts.find(
    (account) => account.kind === 'local' && account.localPath === selected
  )
  if (existing) {
    await invoke('local_restore', { accounts: [{ account: existing.id, path: selected }] })
    return saveConfig({ activeAccountId: existing.id })
  }

  const info = await invoke<LocalOpenInfo>('local_open', { path: selected })
  return addLocalAccountFile({ id: info.id, name: info.name, path: info.path, format: info.format })
}

/** Reopens the local files and offline mail copies remembered in the user's config at app start. */
export async function restoreLocalFiles(): Promise<void> {
  const config = await loadConfig()
  const local = config.accounts
    .filter((account) => account.kind === 'local' && account.localPath)
    .map((account) => ({ account: account.id, path: account.localPath as string }))
  // Microsoft 365 offline copies run under `offline:<account id>` so they never collide with a
  // local file account or with the online Graph handlers.
  const offline = config.accounts
    .filter((account) => account.kind !== 'local' && account.offlinePath)
    .map((account) => ({ account: `offline:${account.id}`, path: account.offlinePath as string }))
  const accounts = [...local, ...offline]
  if (!accounts.length) return
  await invoke('local_restore', { accounts })
}

/** Closes the reader for a local file and removes it from the account list. */
export async function closeLocalFile(accountId: string): Promise<Awaited<ReturnType<typeof loadConfig>>> {
  await invoke('local_close', { account: accountId })
  return removeAccount(accountId)
}
