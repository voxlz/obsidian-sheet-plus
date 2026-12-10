import type { FUniver } from '@univerjs/core/facade'

/**
 * Obsidian commands registered in `main.ts` and the vault event handlers run
 * outside the React tree, so sheet views publish their Univer facade here.
 * The most recently registered instance is considered active.
 */
const instances = new Map<FUniver, string | undefined>()

export function registerUniverApi(api: FUniver, filePath?: string): void {
  instances.set(api, filePath)
}

export function unregisterUniverApi(api: FUniver): void {
  instances.delete(api)
}

export function getActiveUniverApi(): FUniver | null {
  let latest: FUniver | null = null

  for (const api of instances.keys()) {
    latest = api
  }

  return latest
}

/** The open sheet view showing `filePath`, if any. */
export function getUniverApiForPath(filePath: string): FUniver | null {
  for (const [api, path] of instances) {
    if (path === filePath) {
      return api
    }
  }

  return null
}

/** File path of a given open sheet view. */
export function getPathForUniverApi(api: FUniver): string | undefined {
  return instances.get(api)
}
