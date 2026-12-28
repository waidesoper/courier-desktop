import { useEffect, useMemo, useState } from 'react'
import { effectiveClientId } from '@shared/entra'
import type { AccountConfig, AppConfig } from '@shared/types'
import { api, errorMessage } from './api'
import { CalendarView } from './components/CalendarView'
import { Composer } from './components/Composer'
import { ContactsView } from './components/ContactsView'
import { Icon } from './components/Icons'
import { MailView } from './components/MailView'
import { SettingsView } from './components/SettingsView'
import { TasksView } from './components/TasksView'
import { useToast } from './components/Toast'
import { Spinner } from './components/ui'
import { appName } from './platform/chrome-shim'
import { useTheme } from './theme'
import type { ComposeInit, Identity, View } from './types'
import { parseMailto } from './utils'

const NAV: Array<{ view: View; label: string; icon: 'mail' | 'calendar' | 'tasks' | 'contacts' }> = [
  { view: 'mail', label: 'Mail', icon: 'mail' },
  { view: 'calendar', label: 'Calendar', icon: 'calendar' },
  { view: 'tasks', label: 'Tasks', icon: 'tasks' },
  { view: 'contacts', label: 'Contacts', icon: 'contacts' }
]

function identitiesFor(account: AccountConfig): Identity[] {
  const list: Identity[] = [
    { address: account.address, displayName: account.displayName || account.address, kind: 'self' }
  ]
  const seen = new Set([account.address.toLowerCase()])
  for (const mailbox of account.sharedMailboxes) {
    const key = mailbox.address.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    list.push({ address: mailbox.address, displayName: mailbox.displayName || mailbox.address, kind: 'shared' })
  }
  for (const identity of account.sendAsIdentities) {
    const key = identity.address.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    list.push({ address: identity.address, displayName: identity.displayName || identity.address, kind: 'sendAs' })
  }
  return list
}

export default function App() {
  const [config, setConfig] = useState<AppConfig | null>(null)
  const [loadError, setLoadError] = useState<string | null>(null)
  const [view, setView] = useState<View>('mail')
  const [mailbox, setMailbox] = useState('')
  const [compose, setCompose] = useState<{ init: ComposeInit; id: number } | null>(null)
  const [refreshToken, setRefreshToken] = useState(0)
  const [openingFile, setOpeningFile] = useState(false)
  const { push } = useToast()
  const { theme, toggle: toggleTheme } = useTheme()
  const brandName = appName()

  useEffect(() => {
    let alive = true
    void (async () => {
      try {
        await api.restoreLocalFiles().catch(() => undefined)
        const loaded = await api.getConfig()
        if (alive) setConfig(loaded)
      } catch (error) {
        if (alive) setLoadError(errorMessage(error))
      }
    })()
    return () => {
      alive = false
    }
  }, [])

  const account = config
    ? config.accounts.find((item) => item.id === config.activeAccountId) ?? config.accounts[0] ?? null
    : null
  const isLocalAccount = account?.kind === 'local'
  const onboarded = Boolean(config && account && (isLocalAccount || effectiveClientId(config)))
  const identities = useMemo(() => (account ? identitiesFor(account) : []), [account])

  useEffect(() => {
    setMailbox('')
  }, [account?.id])

  const openCompose = (init: ComposeInit) => {
    if (isLocalAccount) {
      push('PST/OST files are open read-only in Courier. You can read items and save attachments.', 'error')
      return
    }
    setCompose({ init, id: Date.now() })
  }

  const openLocalFile = async () => {
    setOpeningFile(true)
    try {
      const updated = await api.openLocalFile()
      if (updated) {
        setConfig(updated)
        setMailbox('')
        setView('mail')
      }
    } catch (error) {
      push(errorMessage(error), 'error')
    } finally {
      setOpeningFile(false)
    }
  }

  // The declared protocol handler opens app.html?mailto=<link>; read it once, before the URL is tidied.
  const [mailtoFromUrl] = useState(
    () => new URLSearchParams(window.location.search).get('mailto') ?? ''
  )

  /**
   * A mailto: link can arrive as the `mailto` query parameter of this page. It opens a composer with
   * the link's fields filled in, then the URL is tidied.
   */
  useEffect(() => {
    if (!onboarded || !mailtoFromUrl) return
    const fields = parseMailto(mailtoFromUrl)
    if (fields) openCompose({ mode: 'new', ...fields })
    const url = new URL(window.location.href)
    url.searchParams.delete('mailto')
    window.history.replaceState(null, '', url.toString())
  }, [onboarded, mailtoFromUrl])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!onboarded) return
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 'n') {
        event.preventDefault()
        openCompose({ mode: 'new' })
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [onboarded])

  if (loadError) {
    return (
      <div className="app">
        <div className="empty-state">
          <Icon name="shield" size={32} />
          <strong>{brandName} could not start</strong>
          <span>{loadError}</span>
        </div>
      </div>
    )
  }

  if (!config) {
    return (
      <div className="app">
        <div className="empty-state">
          <Spinner label={`Starting ${brandName}…`} />
        </div>
      </div>
    )
  }

  if (!onboarded) {
    return (
      <div className="app">
        <div className="content">
          <section className="card" style={{ marginBottom: 16 }}>
            <div className="card-head">
              <div>
                <h2>Open an Outlook data file</h2>
                <p className="hint" style={{ margin: 0 }}>
                  Read mail, calendar, contacts and tasks from a <strong>.pst</strong> or <strong>.ost</strong> file on
                  this computer. {brandName} opens these files read-only and never changes them.
                </p>
              </div>
            </div>
            <button type="button" className="btn primary" onClick={() => void openLocalFile()} disabled={openingFile}>
              <Icon name="folder" size={15} /> {openingFile ? 'Opening…' : 'Open PST/OST file'}
            </button>
          </section>
          <SettingsView config={config} activeAccount={null} welcome onConfigChange={setConfig} />
        </div>
      </div>
    )
  }

  const activeAccount = account!
  const context = { accountId: activeAccount.id, mailbox }

  const switchAccount = async (accountId: string) => {
    try {
      setConfig(await api.saveConfig({ activeAccountId: accountId }))
      setMailbox('')
    } catch (error) {
      push(errorMessage(error), 'error')
    }
  }

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <span className="brand-mark">{brandName.slice(0, 1).toUpperCase()}</span>
          {brandName}
        </div>

        <nav className="tabs">
          {NAV.map((item) => (
            <button
              key={item.view}
              type="button"
              className={`tab ${view === item.view ? 'active' : ''}`}
              onClick={() => setView(item.view)}
            >
              <Icon name={item.icon} size={16} />
              {item.label}
            </button>
          ))}
        </nav>

        <div className="spacer" />

        <button
          type="button"
          className="btn small ghost"
          onClick={() => void openLocalFile()}
          disabled={openingFile}
          title="Open an Outlook PST or OST file from this computer"
        >
          <Icon name="folder" size={14} /> {openingFile ? 'Opening…' : 'Open file'}
        </button>

        {config.accounts.length > 1 ? (
          <select
            className="select"
            value={activeAccount.id}
            title="Account"
            onChange={(event) => switchAccount(event.target.value)}
          >
            {config.accounts.map((item) => (
              <option key={item.id} value={item.id}>
                {item.displayName || item.address}
                {item.kind !== 'local' && item.offlineOnly ? ' (offline copy)' : ''}
              </option>
            ))}
          </select>
        ) : null}

        {!isLocalAccount && account?.offlineOnly ? (
          <span className="tag" title="Mail is read from the offline PST copy on this computer">
            Offline copy
          </span>
        ) : null}

        {isLocalAccount ? (
          <select className="select" value="" title="Mailbox" disabled>
            <option value="">On this computer · {activeAccount.address}</option>
          </select>
        ) : (
          <select
            className="select"
            value={mailbox}
            title="Mailbox"
            onChange={(event) => setMailbox(event.target.value)}
          >
            <option value="">My mailbox · {activeAccount.address}</option>
            {activeAccount.sharedMailboxes.map((item) => (
              <option key={item.address} value={item.address}>
                Shared · {item.displayName}
              </option>
            ))}
          </select>
        )}

        {!isLocalAccount ? (
          <button type="button" className="btn primary small" onClick={() => openCompose({ mode: 'new' })}>
            <Icon name="plus" size={14} /> New
          </button>
        ) : null}

        <button
          type="button"
          className="icon-btn"
          title={theme === 'dark' ? 'Switch to light appearance' : 'Switch to dark appearance'}
          aria-label={theme === 'dark' ? 'Switch to light appearance' : 'Switch to dark appearance'}
          onClick={toggleTheme}
        >
          <Icon name={theme === 'dark' ? 'sun' : 'moon'} size={18} />
        </button>

        <button
          type="button"
          className={`icon-btn ${view === 'settings' ? 'active' : ''}`}
          title="Settings"
          aria-label="Settings"
          onClick={() => setView('settings')}
        >
          <Icon name="settings" size={18} />
        </button>
      </header>

      <div className="workspace">
        <main className="content">
          {view === 'mail' ? (
            <MailView
              key={activeAccount.id}
              account={activeAccount}
              mailbox={mailbox}
              refreshToken={refreshToken}
              onMailboxChange={setMailbox}
              onCompose={openCompose}
              onEditDraft={(message) => openCompose({ mode: 'new', draft: message })}
              favourites={config.favourites}
              quickActions={config.quickActions}
              trustedSenders={config.trustedSenders}
              onConfigChange={setConfig}
            />
          ) : null}
          {view === 'calendar' ? <CalendarView account={activeAccount} mailbox={mailbox} /> : null}
          {view === 'tasks' ? <TasksView context={context} mailbox={mailbox} /> : null}
          {view === 'contacts' ? (
            <ContactsView account={activeAccount} mailbox={mailbox} onCompose={openCompose} />
          ) : null}
          {view === 'settings' ? (
            <SettingsView config={config} activeAccount={activeAccount} onConfigChange={setConfig} />
          ) : null}
        </main>
      </div>

      {mailbox ? (
        <div className="hint" style={{ padding: '4px 16px 6px', background: 'var(--surface)', borderTop: '1px solid var(--border)' }}>
          Working in the delegated mailbox {mailbox}
        </div>
      ) : null}

      {compose ? (
        <Composer
          key={compose.id}
          context={context}
          account={activeAccount}
          identities={identities}
          signatures={config.signatures}
          templates={config.templates}
          initial={compose.init}
          onClose={() => setCompose(null)}
          onSent={() => setRefreshToken((value) => value + 1)}
          onDraftChange={() => setRefreshToken((value) => value + 1)}
        />
      ) : null}
    </div>
  )
}
