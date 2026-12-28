/**
 * Recognises the messages a web view produces when it cannot reach the network. Used by the desktop
 * offline fallback: when a Microsoft Graph call fails this way, Courier reads the offline PST copy.
 */

const CONNECTIVITY =
  /failed to fetch|load failed|networkerror|network request failed|internet disconnected|err_internet_disconnected|fetch failed|econnrefused|econnreset|enotfound|network is unreachable|not connected to the internet|could not reach microsoft|network connection was lost|timed out/i

export function isConnectivityErrorText(text: string): boolean {
  return CONNECTIVITY.test(text)
}

export function isConnectivityError(error: unknown): boolean {
  if (error instanceof TypeError) return true
  const text = error instanceof Error ? error.message : String(error)
  return CONNECTIVITY.test(text)
}
