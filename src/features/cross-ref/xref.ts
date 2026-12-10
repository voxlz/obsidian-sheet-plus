import type { FUniver } from '@univerjs/core/facade'
import { DataValidationErrorStyle } from '@univerjs/core'
import type { FWorksheet } from '@univerjs/sheets/facade'
import { deserializeRangeWithSheet, unquoteSheetName } from '@univerjs/engine-formula'
import { t } from '../../lang/helpers'
import { buildDeclarationMap, collectIdCells, linkIdCells } from './cross-ref'

export const XREF_FUNCTION_NAME = 'XREF'

export interface XrefTarget {
  sheetName: string
  /** 0-based column index in the declaring sheet. */
  column: number
  /** The reference exactly as the user typed it, e.g. `Items!C`. */
  reference: string
}

export interface XrefDirective {
  /** Cell holding the formula. */
  row: number
  column: number
  target: XrefTarget
}

// `=XREF(Items!C)` / `=XREF('My Sheet'!C:C)` / lowercase.
const XREF_PATTERN = /^\s*=\s*XREF\s*\(\s*(.+?)\s*\)\s*$/i

/** Parse a cell formula as an XREF directive. Returns null for anything else. */
export function parseXrefFormula(formula: string | null | undefined): XrefTarget | null {
  if (!formula) {
    return null
  }

  const match = XREF_PATTERN.exec(formula)

  if (!match) {
    return null
  }

  const reference = match[1]

  try {
    const parsed = deserializeRangeWithSheet(reference)
    const sheetName = parsed.sheetName ? unquoteSheetName(parsed.sheetName).trim() : ''

    if (!sheetName || !parsed.range || parsed.range.endColumn !== parsed.range.startColumn) {
      return null
    }

    return { sheetName, column: parsed.range.startColumn, reference }
  }
  catch {
    return null
  }
}

/** Every XREF directive in the sheet's used range. */
export function findXrefDirectives(sheet: FWorksheet): XrefDirective[] {
  const lastRow = sheet.getLastRow()
  const lastColumn = sheet.getLastColumn()

  if (lastRow < 0 || lastColumn < 0) {
    return []
  }

  const formulas = sheet.getRange(0, 0, lastRow + 1, lastColumn + 1).getFormulas()
  const directives: XrefDirective[] = []

  for (let row = 0; row < formulas.length; row++) {
    const rowFormulas = formulas[row] ?? []

    for (let column = 0; column < rowFormulas.length; column++) {
      const target = parseXrefFormula(rowFormulas[column])

      if (target) {
        directives.push({ row, column, target })
      }
    }
  }

  return directives
}

export interface ApplyXrefResult {
  applied: number
  skipped: number
  linked: number
  unmatched: number
}

/**
 * Apply one directive: validate the column below it against the declaring
 * column, then link the values that already match.
 *
 * The declaring column's first row is treated as a header and skipped, which is
 * what keeps header text out of the dropdown.
 */
export async function applyXrefDirective(
  api: FUniver,
  sheet: FWorksheet,
  directive: XrefDirective,
): Promise<ApplyXrefResult> {
  const workbook = api.getActiveWorkbook()

  if (!workbook) {
    throw new Error(t('CROSS_REF_ERR_NO_WORKBOOK'))
  }

  const declaringSheet = workbook.getSheetByName(directive.target.sheetName)

  if (!declaringSheet) {
    throw new Error(`${t('CROSS_REF_ERR_SHEET_NOT_FOUND')}: ${directive.target.sheetName}`)
  }

  const declaringLastRow = declaringSheet.getLastRow()
  const declaringStartRow = declaringLastRow >= 1 ? 1 : 0
  const declaringRange = declaringSheet.getRange(
    declaringStartRow,
    directive.target.column,
    Math.max(declaringLastRow - declaringStartRow + 1, 1),
    1,
  )

  const governedStartRow = directive.row + 1
  const governedLastRow = Math.max(sheet.getLastRow(), governedStartRow)
  const governedRange = sheet.getRange(
    governedStartRow,
    directive.column,
    governedLastRow - governedStartRow + 1,
    1,
  )

  const rule = api.newDataValidation()
    .requireValueInRange(declaringRange)
    .setAllowInvalid(false)
    .setAllowBlank(true)
    .setOptions({
      showErrorMessage: true,
      errorStyle: DataValidationErrorStyle.STOP,
      errorTitle: t('XREF_VALIDATION_TITLE'),
      error: t('XREF_VALIDATION_ERROR').replace('{reference}', directive.target.reference),
    })
    .build()

  const expectedFormula = rule.rule.formula1
  const existing = governedRange.getDataValidations()
  const alreadyApplied = existing.some(item => item.getCriteriaValues()[1] === expectedFormula)

  if (!alreadyApplied) {
    governedRange.setDataValidation(rule)
  }

  const declarationByKey = buildDeclarationMap(collectIdCells(declaringSheet, declaringRange.getRange()))
  const linkResult = await linkIdCells(
    api,
    workbook.getId(),
    sheet.getSheetId(),
    collectIdCells(sheet, governedRange.getRange()),
    declaringSheet.getSheetId(),
    declarationByKey,
  )

  return {
    applied: alreadyApplied ? 0 : 1,
    skipped: alreadyApplied ? 1 : 0,
    linked: linkResult.linked,
    unmatched: linkResult.unmatched,
  }
}

/** Apply every directive found in the sheet. */
export async function applyAllXrefDirectives(
  api: FUniver,
  sheet: FWorksheet,
): Promise<{ directives: number } & ApplyXrefResult> {
  const directives = findXrefDirectives(sheet)
  let applied = 0
  let skipped = 0
  let linked = 0
  let unmatched = 0

  for (const directive of directives) {
    const result = await applyXrefDirective(api, sheet, directive)
    applied += result.applied
    skipped += result.skipped
    linked += result.linked
    unmatched += result.unmatched
  }

  return { directives: directives.length, applied, skipped, linked, unmatched }
}
