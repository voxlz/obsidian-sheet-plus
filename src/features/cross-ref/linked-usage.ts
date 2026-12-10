import type { App } from 'obsidian'
import { TFile } from 'obsidian'
import type { CrossFileBinding } from './bindings'
import { describeSource } from './bindings'
import { rangeValues, readWorkbook } from './external-source'
import type { ReferenceCheckResult } from './reference-check'
import { findUnreferenced } from './reference-check'

export interface LinkedUsageReport extends ReferenceCheckResult {
  /** Linked dropdown ranges that were inspected. */
  targets: string[]
  /** True when no linked dropdown reads from the selected column. */
  noLinks: boolean
  /** Distinct values that are referenced, usable as a validation allow-list. */
  referencedValues: string[]
  /** How many times each value appears across the linked cells, keyed lowercase. */
  referencedCounts: Record<string, number>
}

/**
 * Check the selected values against the cells of every linked dropdown that
 * reads from the same column. A value is "used" when at least one such cell
 * holds it.
 */
export async function checkSelectionAgainstLinks(
  app: App,
  activePath: string,
  activeSheetName: string,
  columns: number[],
  values: string[],
  bindings: CrossFileBinding[],
): Promise<LinkedUsageReport> {
  const matching = bindings.filter(binding =>
    binding.sourcePath === activePath
    && binding.sourceKind !== 'sheetNames'
    && binding.sourceSheet === activeSheetName
    && columns.includes(binding.sourceColumn),
  )

  const referenced: string[] = []
  const counts = new Map<string, number>()
  const targets: string[] = []
  const cache = new Map<string, Awaited<ReturnType<typeof readWorkbook>>>()

  for (const binding of matching) {
    let workbook = cache.get(binding.targetPath)

    if (workbook === undefined) {
      const file = app.vault.getAbstractFileByPath(binding.targetPath)
      workbook = file instanceof TFile ? await readWorkbook(app, file) : null
      cache.set(binding.targetPath, workbook ?? null)
    }

    const sheet = workbook
      ? Object.values(workbook.sheets).find(candidate => candidate.id === binding.sheetId)
      : undefined

    if (!sheet) {
      continue
    }

    const cellValues = rangeValues(sheet, binding.range)
    referenced.push(...cellValues)

    for (const value of cellValues) {
      const key = value.trim().toLowerCase()
      counts.set(key, (counts.get(key) ?? 0) + 1)
    }

    targets.push(describeSource(binding))
  }

  const base = findUnreferenced(values, referenced)

  return {
    ...base,
    targets: [...new Set(targets)],
    noLinks: matching.length === 0,
    referencedValues: [...new Set(referenced.map(value => value.trim()).filter(Boolean))],
    referencedCounts: Object.fromEntries(counts),
  }
}
