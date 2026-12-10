import type { App } from 'obsidian'

/**
 * Debug helper: uncaught errors and React render errors are written to a file
 * inside the plugin directory so they can be inspected without DevTools.
 * Remove once the cross-reference work is stable.
 */
let write: ((scope: string, error: unknown) => void) | null = null

export function setupErrorLog(app: App, pluginDir: string | undefined): void {
  if (!pluginDir) {
    return
  }

  const file = `${pluginDir}/debug.log`

  write = (scope, error) => {
    const detail = error instanceof Error
      ? `${error.name}: ${error.message}\n${error.stack ?? ''}`
      : typeof error === 'string' ? error : JSON.stringify(error)
    const line = `[${new Date().toISOString()}] ${scope}\n${detail}\n\n`

    void app.vault.adapter.append(file, line).catch(() => {})
  }

  window.addEventListener('error', (event) => {
    write?.('window.error', event.error ?? event.message)
  })

  window.addEventListener('unhandledrejection', (event) => {
    write?.('unhandledrejection', event.reason)
  })
}

export function logCaughtError(scope: string, error: unknown): void {
  write?.(scope, error)
}

/** Diagnostic line in debug.log; harmless when the sink is not installed. */
export function logInfo(scope: string, message: string): void {
  write?.(scope, message)
}
