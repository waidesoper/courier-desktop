import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import type { Rule } from 'postcss'
import { defineConfig } from 'vite'

const root = import.meta.dirname
const ROOT_SELECTOR = '#courier-root.courier-app'

/**
 * The Courier styles were written for the Nextcloud app page. They are scoped to the app root so
 * they do not leak into the host page. The desktop page uses the same root id and class, so the
 * same scoping keeps the styles unchanged.
 */
const scopeCourierCss = {
  postcssPlugin: 'scope-courier-css',
  Rule(rule: Rule) {
    const parent = rule.parent as { type?: string; name?: string } | undefined
    if (parent?.type === 'atrule' && /keyframes$/i.test(parent.name ?? '')) return
    rule.selectors = rule.selectors.map((selector) => {
      const trimmed = selector.trim()
      if (
        trimmed.startsWith(ROOT_SELECTOR) ||
        trimmed.startsWith(':root') ||
        trimmed.startsWith('.print-sheet') ||
        trimmed.startsWith('.drag-ghost') ||
        trimmed === 'html' ||
        trimmed === 'body' ||
        trimmed.startsWith('body >')
      ) {
        return selector
      }
      return `${ROOT_SELECTOR} ${trimmed}`
    })
  }
}

/**
 * Organisation builds bake the Entra application (client) ID, tenant and app name into the app, so
 * users do not type them. Set COURIER_CLIENT_ID, COURIER_TENANT and COURIER_APP_NAME when building;
 * `bun run package:org` does this for you. The Entra values are public identifiers, not secrets.
 */
function organisationDefaults(): { clientId: string; tenant: string; appName: string } {
  const clientId = (process.env.COURIER_CLIENT_ID ?? '').trim()
  const tenant = (process.env.COURIER_TENANT ?? '').trim()
  const appName = (process.env.COURIER_APP_NAME ?? '').trim() || 'Courier'
  if (appName.length > 48 || !/^[A-Za-z0-9][A-Za-z0-9 ._-]*$/.test(appName)) {
    throw new Error(
      'COURIER_APP_NAME must be 1 to 48 characters and use only letters, digits, spaces, dots, hyphens and underscores.'
    )
  }
  const guid = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/
  if (clientId && !guid.test(clientId)) {
    throw new Error(
      'COURIER_CLIENT_ID must be the Entra application (client) ID as a GUID, for example 12345678-1234-1234-1234-123456789abc.'
    )
  }
  if (tenant) {
    const alias = ['organizations', 'common', 'consumers'].includes(tenant.toLowerCase())
    const domain = /^[A-Za-z0-9](?:[A-Za-z0-9.-]*[A-Za-z0-9])?$/.test(tenant) && tenant.includes('.')
    if (!guid.test(tenant) && !domain && !alias) {
      throw new Error(
        'COURIER_TENANT must be a tenant ID (GUID), a domain such as contoso.onmicrosoft.com, or organizations, common or consumers.'
      )
    }
    if (!clientId) {
      throw new Error('Set COURIER_CLIENT_ID together with COURIER_TENANT.')
    }
  }
  return { clientId, tenant, appName }
}

const organisation = organisationDefaults()

const htmlBrand = {
  name: 'courier-app-name',
  transformIndexHtml(html: string) {
    const escaped = organisation.appName
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;')
    return html.replaceAll('%COURIER_APP_NAME%', escaped)
  }
}

export default defineConfig({
  define: {
    __COURIER_CLIENT_ID__: JSON.stringify(organisation.clientId),
    __COURIER_TENANT__: JSON.stringify(organisation.tenant),
    __COURIER_APP_NAME__: JSON.stringify(organisation.appName)
  },
  base: './',
  publicDir: false,
  resolve: {
    alias: {
      '@shared': resolve(root, 'src/shared'),
      '@': resolve(root, 'src/renderer/src')
    }
  },
  plugins: [react(), htmlBrand],
  clearScreen: false,
  server: {
    host: '127.0.0.1',
    port: 1420,
    strictPort: true
  },
  css: {
    postcss: {
      plugins: [scopeCourierCss]
    }
  },
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    target: 'es2022',
    cssCodeSplit: false,
    rollupOptions: {
      input: resolve(root, 'index.html')
    }
  }
})
