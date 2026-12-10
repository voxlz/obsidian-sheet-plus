import type { IWorkbookData, IRange } from '@univerjs/core'
import { DataValidationErrorStyle, DataValidationType } from '@univerjs/core'
import type { FUniver } from '@univerjs/core/facade'
import type { App } from 'obsidian'
import { TFile } from 'obsidian'
import { t } from '../../lang/helpers'
import { columnLetter, columnValues, findSheetByName, readWorkbook, sheetNames } from './external-source'
import { linkedSourceOf, markLinkedRule } from './linked-label'

/**
 * A cross-file dropdown binding: the target cells keep a list validation whose
 * values are read from a column in another sheet file.
 *
 * Univer cannot reference a sheet in another workbook, so the values are copied
 * into the rule. The binding is what lets the plugin re-copy them automatically
 * when the source file changes.
 */
export interface CrossFileBinding {
  /** Sheet file that owns the dropdown cells. */
  targetPath: string
  /** Sheet id inside the target file. */
  sheetId: string
  /** Cells the dropdown applies to. */
  range: IRange
  /** Sheet file the values come from. */
  sourcePath: string
  /** Sheet name inside the source file. */
  sourceSheet: string
  /** 0-based column index in the source sheet. */
  sourceColumn: number
  /** `column` (default) or the source file's sheet names. */
  sourceKind?: 'column' | 'sheetNames'
  /** Multi-select dropdown instead of single value. */
  multiple?: boolean
}

export interface BindingStore {
  getBindings: () => CrossFileBinding[]
  setBindings: (bindings: CrossFileBinding[]) => void
}

function sameRange(a: IRange, b: IRange): boolean {
  return a.startRow === b.startRow
    && a.endRow === b.endRow
    && a.startColumn === b.startColumn
    && a.endColumn === b.endColumn
}

export function buildValidationRule(api: FUniver, values: string[], sourceLabel: string, multiple = false) {
  const rule = api.newDataValidation()
    .requireValueInList(values, multiple)
    .setAllowInvalid(false)
    .setAllowBlank(true)
    .setOptions({
      showErrorMessage: true,
      errorStyle: DataValidationErrorStyle.STOP,
      errorTitle: t('XREF_VALIDATION_TITLE'),
      error: t('CROSS_FILE_VALIDATION_ERROR').replace('{source}', sourceLabel),
    })
    .build()

  // Stays a plain list rule; the marker only affects how the panel names it.
  markLinkedRule(rule.rule, sourceLabel)

  return rule
}

export function formatSource(sourcePath: string, sourceSheet: string, sourceColumn: number): string {
  const fileName = sourcePath.split('/').pop() ?? sourcePath
  return `${fileName} · ${sourceSheet}!${columnLetter(sourceColumn)}`
}

export function describeSource(binding: CrossFileBinding): string {
  if (binding.sourceKind === 'sheetNames') {
    const fileName = binding.sourcePath.split('/').pop() ?? binding.sourcePath
    return `${fileName} · sheet names`
  }

  return formatSource(binding.sourcePath, binding.sourceSheet, binding.sourceColumn)
}

/** Read the current values of a binding's source column, or null if it is gone. */
async function readBindingValues(
  app: App,
  binding: CrossFileBinding,
  cache: Map<string, IWorkbookData | null>,
): Promise<string[] | null> {
  let workbook = cache.get(binding.sourcePath)

  if (workbook === undefined) {
    const file = app.vault.getAbstractFileByPath(binding.sourcePath)
    workbook = file instanceof TFile ? await readWorkbook(app, file) : null
    cache.set(binding.sourcePath, workbook ?? null)
  }

  if (!workbook) {
    return null
  }

  if (binding.sourceKind === 'sheetNames') {
    const names = sheetNames(workbook)
    return names.length > 0 ? names : null
  }

  const sheet = findSheetByName(workbook, binding.sourceSheet)

  if (!sheet) {
    return null
  }

  const values = columnValues(sheet, binding.sourceColumn)

  return values.length > 0 ? values : null
}

export interface RefreshSummary {
  updated: number
  unchanged: number
  skipped: number
}

/**
 * Re-apply every binding that targets `targetPath`, skipping rules whose values
 * already match. Cheap enough to run whenever a source file is saved.
 */
export async function refreshBindings(
  app: App,
  api: FUniver,
  targetPath: string,
  bindings: CrossFileBinding[],
): Promise<RefreshSummary> {
  const summary: RefreshSummary = { updated: 0, unchanged: 0, skipped: 0 }
  const workbook = api.getActiveWorkbook()

  if (!workbook) {
    summary.skipped = bindings.filter(binding => binding.targetPath === targetPath).length
    return summary
  }

  const cache = new Map<string, IWorkbookData | null>()

  for (const binding of bindings) {
    if (binding.targetPath !== targetPath) {
      continue
    }

    const sheet = workbook.getSheetBySheetId(binding.sheetId)

    if (!sheet) {
      summary.skipped++
      continue
    }

    const values = await readBindingValues(app, binding, cache)

    if (!values) {
      summary.skipped++
      continue
    }

    const range = sheet.getRange(binding.range)
    const sourceLabel = describeSource(binding)
    const multiple = binding.multiple ?? false
    const rule = buildValidationRule(api, values, sourceLabel, multiple)
    const existing = range.getDataValidation()
    const expectedType = multiple ? DataValidationType.LIST_MULTIPLE : DataValidationType.LIST

    if (
      existing
      && existing.getCriteriaType() === expectedType
      && existing.getCriteriaValues()[1] === rule.rule.formula1
      && linkedSourceOf(existing.rule) === sourceLabel
    ) {
      summary.unchanged++
      continue
    }

    try {
      // Adding without clearing would stack a second rule on the same cells.
      range.setDataValidation(null)
      range.setDataValidation(rule)
      summary.updated++
    }
    catch {
      summary.skipped++
    }
  }

  return summary
}

/** Add or replace the binding for a target range. */
export function upsertBinding(bindings: CrossFileBinding[], next: CrossFileBinding): CrossFileBinding[] {
  const remaining = bindings.filter(binding =>
    !(binding.targetPath === next.targetPath
      && binding.sheetId === next.sheetId
      && sameRange(binding.range, next.range)),
  )

  return [...remaining, next]
}

/** Remove the binding for a target range (used when unlinking). */
export function removeBinding(bindings: CrossFileBinding[], target: CrossFileBinding): CrossFileBinding[] {
  return bindings.filter(binding =>
    !(binding.targetPath === target.targetPath
      && binding.sheetId === target.sheetId
      && sameRange(binding.range, target.range)),
  )
}

/** Drop the validation rule attached to a binding, leaving the cells empty. */
export function clearBindingValidation(api: FUniver, binding: CrossFileBinding): void {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getSheetBySheetId(binding.sheetId)

  sheet?.getRange(binding.range).setDataValidation(null)
}
