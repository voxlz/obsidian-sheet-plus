import type { FUniver } from '@univerjs/core/facade'
import type { App, TFile } from 'obsidian'
import { Notice } from 'obsidian'
import { t } from '../../lang/helpers'
import type { BindingStore, CrossFileBinding } from './bindings'
import { buildValidationRule, formatSource, upsertBinding } from './bindings'
import type { ColumnOption } from './external-source'
import { listCandidateColumns, readWorkbook } from './external-source'
import { ColumnPicker, SheetFilePicker } from './pickers'
import { LinkedDropdownsModal } from './manage-modal'
import { checkSelectionAgainstLinks } from './linked-usage'
import { setReferenceCounts } from './reference-counts'
import { applyReferenceRule, paintReferenceMarks } from './reference-rule'
import { liveRangeValues } from './live-values'
import type { SourceSpec, UsageCheckStore } from './usage-check'
import { sameCheck, toLinkedCheck } from './usage-check'
import { getPathForUniverApi } from './univer-registry'

/** True when the facade still points at a live workbook. */
export function hasActiveWorkbook(api: FUniver | null): api is FUniver {
  if (!api) {
    return false
  }

  try {
    return !!api.getActiveWorkbook()
  }
  catch {
    // A disposed instance throws instead of returning null.
    return false
  }
}

function reportError(error: unknown): void {
  const message = error instanceof Error ? error.message : String(error)
  new Notice(message)
}

/**
 * Cross-file dropdown: pick a sheet file, then one of its columns, and the
 * current selection gets a list validation built from that column.
 *
 * The binding is stored so the values can be re-read automatically when the
 * source file is saved.
 */
export function openExternalListPicker(
  app: App,
  api: FUniver,
  store: BindingStore,
  isSheetFile: (file: TFile) => boolean,
  multiple = false,
): void {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()

  if (!workbook || !sheet || !workbook.getActiveRange()) {
    new Notice(t('CROSS_REF_ERR_NO_SELECTION'))
    return
  }

  const targetPath = getPathForUniverApi(api)

  if (!targetPath) {
    new Notice(t('CROSS_FILE_NO_TARGET'))
    return
  }

  const files = app.vault.getFiles().filter(isSheetFile).sort((a, b) => a.path.localeCompare(b.path))

  if (files.length === 0) {
    new Notice(t('CROSS_FILE_NO_FILES'))
    return
  }

  new SheetFilePicker(app, files, t('CROSS_FILE_PICK_FILE'), (file) => {
    void (async () => {
      try {
        const sourceWorkbook = await readWorkbook(app, file)

        if (!sourceWorkbook) {
          new Notice(t('CROSS_FILE_UNREADABLE').replace('{file}', file.path))
          return
        }

        const options = listCandidateColumns(file, sourceWorkbook)

        if (options.length === 0) {
          new Notice(t('CROSS_FILE_NO_COLUMNS').replace('{file}', file.path))
          return
        }

        new ColumnPicker(app, options, t('CROSS_FILE_PICK_COLUMN'), (option) => {
          applyExternalList(app, api, store, targetPath, option, multiple)
        }).open()
      }
      catch (error) {
        reportError(error)
      }
    })()
  }).open()
}

function applyExternalList(
  _app: App,
  api: FUniver,
  store: BindingStore,
  targetPath: string,
  option: ColumnOption,
  multiple: boolean,
): void {
  try {
    const workbook = api.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const activeRange = workbook?.getActiveRange()

    if (!workbook || !sheet || !activeRange) {
      throw new Error(t('CROSS_REF_ERR_NO_SELECTION'))
    }

    const label = option.kind === 'sheetNames'
      ? `${option.file.basename} · sheet names`
      : formatSource(option.file.path, option.sheetName, option.column)
    const rule = buildValidationRule(api, option.values, label, multiple)
    const range = activeRange.getRange()

    // Replace any previous rule on these cells instead of stacking a new one.
    activeRange.setDataValidation(null)
    activeRange.setDataValidation(rule)

    const binding: CrossFileBinding = {
      targetPath,
      sheetId: sheet.getSheetId(),
      range,
      sourcePath: option.file.path,
      sourceSheet: option.sheetName,
      sourceColumn: option.column,
      multiple,
      sourceKind: option.kind,
    }

    store.setBindings(upsertBinding(store.getBindings(), binding))

    new Notice(
      t(multiple ? 'CROSS_FILE_MULTI_RESULT' : 'CROSS_FILE_RESULT')
        .replace('{count}', String(option.values.length))
        .replace('{source}', label),
    )
  }
  catch (error) {
    reportError(error)
  }
}

/** Open our own read-only view of the linked dropdowns in the active file. */
export function openLinkedDropdownsPanel(
  app: App,
  api: FUniver,
  store: BindingStore,
  checkStore: UsageCheckStore,
): void {
  const targetPath = getPathForUniverApi(api)

  if (!targetPath) {
    new Notice(t('CROSS_FILE_NO_TARGET'))
    return
  }

  new LinkedDropdownsModal(app, api, store, checkStore, targetPath).open()
}

/**
 * Check the selected cells against every linked dropdown that reads from the
 * same column: a value passes when at least one linked cell holds it.
 */
export async function checkSelectionUsage(
  app: App,
  api: FUniver,
  bindingStore: BindingStore,
  checkStore: UsageCheckStore,
): Promise<void> {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()
  const activeRange = workbook?.getActiveRange()
  const targetPath = getPathForUniverApi(api)

  if (!workbook || !sheet || !activeRange || !targetPath) {
    new Notice(t('CROSS_REF_ERR_NO_SELECTION'))
    return
  }

  try {
    const range = activeRange.getRange()
    const columns: number[] = []

    for (let column = range.startColumn; column <= range.endColumn; column++) {
      columns.push(column)
    }

    const bindings = bindingStore.getBindings()
    const report = await checkSelectionAgainstLinks(
      app,
      targetPath,
      sheet.getSheetName(),
      columns,
      liveRangeValues(sheet, range),
      bindings,
    )

    // Persist as a rule so the poller keeps checking it.
    const spec: SourceSpec = {
      filePath: targetPath,
      kind: 'column',
      sheetName: sheet.getSheetName(),
      column: range.startColumn,
    }
    const candidate = toLinkedCheck(spec, range)
    const existing = checkStore.getChecks()

    if (!existing.some(check => sameCheck(check, candidate))) {
      checkStore.setChecks([...existing, candidate])
    }

    // Turn the result into a validation rule: cells whose value is not used by
    // any linked dropdown are flagged in place.
    const counts: Record<string, number> = { ...report.referencedCounts }

    for (const value of liveRangeValues(sheet, range)) {
      const key = value.trim().toLowerCase()

      if (counts[key] === undefined) {
        counts[key] = 0
      }
    }

    setReferenceCounts(sheet.getWorkbook().getUnitId(), sheet.getSheetId(), counts)
    applyReferenceRule(api, sheet.getSheetId(), range, report.referencedValues)
    paintReferenceMarks(api, sheet.getSheetId(), range, report.referencedValues)
  }
  catch (error) {
    reportError(error)
  }
}
