import type { FUniver } from '@univerjs/core/facade'

/**
 * Obsidian commands registered in `main.ts` run outside the React tree, so the
 * Univer facade has to be published for them. Every open sheet view registers
 * its own instance; the most recently registered one is treated as active.
 */
const instances = new Set<FUniver>()

export function registerUniverApi(api: FUniver): void {
  instances.add(api)
}

export function unregisterUniverApi(api: FUniver): void {
  instances.delete(api)
}

export function getActiveUniverApi(): FUniver | null {
  let latest: FUniver | null = null

  for (const api of instances) {
    latest = api
  }

  return latest
}
