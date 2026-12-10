import type { FUniver } from '@univerjs/core/facade'
import type { IRange } from '@univerjs/core'
import { DataValidationErrorStyle, DataValidationRenderMode } from '@univerjs/core'
import { t } from '../../lang/helpers'
import { logInfo } from '../../utils/error-log'
import { markLinkedRule } from './linked-label'
import { referencedRuleType } from './referenced-validator'

/**
 * Attach a validation rule that only accepts values the linked dropdowns
 * actually reference. Cells that fall outside that allow-list get the standard
 * validation error marker — no panel, no report.
 *
 * `showDropDown: false` keeps it validation-only, so the cells do not gain a
 * dropdown arrow.
 */
export function applyReferenceRule(
  api: FUniver,
  sheetId: string,
  range: IRange,
  allowedValues: string[],
): boolean {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getSheetBySheetId(sheetId)

  if (!workbook || !sheet) {
    return false
  }

  const rule = api.newDataValidation()
    .requireValueInList(allowedValues, false, false)
    .setAllowInvalid(false)
    .setAllowBlank(true)
    .setOptions({
      showErrorMessage: true,
      errorStyle: DataValidationErrorStyle.STOP,
      errorTitle: t('REF_RULE_TITLE'),
      error: t('REF_RULE_ERROR'),
      // Plain-text display: keeps the dropdown arrow out of these cells.
      renderMode: DataValidationRenderMode.TEXT,
    })
    .build()

  // A distinct type keeps the dropdown arrow away and labels the rule.
  rule.rule.type = referencedRuleType()
  markLinkedRule(rule.rule, t('REF_RULE_SOURCE'))

  const target = sheet.getRange(range)
  const existing = target.getDataValidation()

  logInfo(
    'reference-rule',
    `apply type=${String(rule.rule.type)} rows=${range.startRow}-${range.endRow} cols=${range.startColumn}-${range.endColumn} allowed=${allowedValues.length} had=${existing ? String(existing.getCriteriaType()) : 'none'}`,
  )

  target.setDataValidation(null)
  target.setDataValidation(rule)

  const after = target.getDataValidation()
  logInfo('reference-rule', `after=${after ? String(after.getCriteriaType()) : 'none'} formula=${String(after ? after.getCriteriaValues()[1] : '').slice(0, 60)}`)

  return true
}

/** Remove the rule from a range (used when the watched check is removed). */
export function clearReferenceRule(api: FUniver, sheetId: string, range: IRange): void {
  api.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getRange(range).setDataValidation(null)
}

const MARK_COLOR = '#ffd7d7'

/** Original background per cell, so clearing restores what the user had. */
const previousBackgrounds = new Map<string, string>()
/** Cells currently carrying the mark, so we only issue commands on change. */
const markedCells = new Set<string>()
/** Last painted set per sheet, so the log only reports real changes. */
const lastPaintSignature = new Map<string, string>()

function sameColor(a: string | undefined | null, b: string): boolean {
  return (a ?? '').trim().toLowerCase() === b.toLowerCase()
}

function cellText(value: unknown): string | null {
  if (typeof value === 'string') {
    const trimmed = value.trim()
    return trimmed || null
  }

  if (typeof value === 'number' || typeof value === 'boolean') {
    return String(value)
  }

  const stream = (value as { body?: { dataStream?: string } } | null)?.body?.dataStream

  if (typeof stream === 'string') {
    const text = stream.replace(/[\r\n]+$/, '').trim()
    return text || null
  }

  return null
}

/**
 * Paint the cells whose value is outside the allow-list, and restore cells that
 * became valid. Univer's own invalid marker depends on an async cache that is
 * reset whenever the rule is replaced, so the visible marker is painted here.
 */
export function paintReferenceMarks(
  api: FUniver,
  sheetId: string,
  range: IRange,
  allowedValues: string[],
): string[] | null {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getSheetBySheetId(sheetId)

  if (!workbook || !sheet) {
    return null
  }

  const allowed = new Set(allowedValues.map(value => value.trim()))
  const numRows = range.endRow - range.startRow + 1
  const numColumns = range.endColumn - range.startColumn + 1
  const values = sheet.getRange(range.startRow, range.startColumn, numRows, numColumns).getValues(true)
  const marked: string[] = []

  for (let rowOffset = 0; rowOffset < numRows; rowOffset++) {
    for (let columnOffset = 0; columnOffset < numColumns; columnOffset++) {
      const row = range.startRow + rowOffset
      const column = range.startColumn + columnOffset
      const key = `${workbook.getId()}|${sheetId}|${row}:${column}`
      const cell = sheet.getRange(row, column, 1, 1)
      const text = cellText(values?.[rowOffset]?.[columnOffset])
      const shouldMark = !!text && !allowed.has(text)

      if (shouldMark) {
        marked.push(key)

        // Trust the sheet, not our bookkeeping: an edit can drop the style we
        // painted, and the cell then has to be marked again.
        if (!sameColor(cell.getBackground(), MARK_COLOR)) {
          if (!previousBackgrounds.has(key)) {
            const original = cell.getBackground()
            if (original && !sameColor(original, MARK_COLOR)) {
              previousBackgrounds.set(key, original)
            }
          }

          cell.setBackgroundColor(MARK_COLOR)
        }

        markedCells.add(key)
        continue
      }

      if (markedCells.has(key) || sameColor(cell.getBackground(), MARK_COLOR)) {
        cell.setBackgroundColor(previousBackgrounds.get(key) ?? '')
        previousBackgrounds.delete(key)
        markedCells.delete(key)
      }
    }
  }

  const signature = marked.join(',')

  if (lastPaintSignature.get(sheetId) !== signature) {
    lastPaintSignature.set(sheetId, signature)
    logInfo('reference-rule', `paint sheet=${sheetId} marked=${marked.length} allowed=${allowed.size}`)
  }

  return marked
}

/** Same as applyReferenceRule but resolves the sheet by its name. */
export function applyReferenceRuleByName(
  api: FUniver,
  sheetName: string,
  range: IRange,
  allowedValues: string[],
): boolean {
  const sheet = api.getActiveWorkbook()?.getSheetByName(sheetName)

  if (!sheet) {
    return false
  }

  return applyReferenceRule(api, sheet.getSheetId(), range, allowedValues)
}
