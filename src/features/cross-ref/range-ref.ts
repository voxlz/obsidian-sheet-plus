import type { IRange } from '@univerjs/core'
import type { FWorkbook, FWorksheet } from '@univerjs/sheets/facade'
import { deserializeRangeWithSheet, unquoteSheetName } from '@univerjs/engine-formula'
import { t } from '../../lang/helpers'

export interface ResolvedRangeRef {
  sheet: FWorksheet
  /** 0-based, inclusive, matching `IRange`. */
  range: IRange
}

function isValidRange(range: IRange | null | undefined): range is IRange {
  return !!range
    && Number.isInteger(range.startRow)
    && Number.isInteger(range.endRow)
    && Number.isInteger(range.startColumn)
    && Number.isInteger(range.endColumn)
    && range.startRow >= 0
    && range.startColumn >= 0
    && range.endRow >= range.startRow
    && range.endColumn >= range.startColumn
}

/**
 * Resolve an A1 reference such as `Projects!A2:A100` against a workbook.
 *
 * A sheet name is required unless `allowActiveSheet` is set, because a bare
 * `A2:A100` would otherwise silently point at whichever sheet happens to be
 * active, which is ambiguous for a cross-sheet operation.
 */
export function resolveRangeRef(
  workbook: FWorkbook,
  input: string,
  allowActiveSheet = false,
): ResolvedRangeRef {
  const ref = input.trim().replace(/^=/, '')

  if (!ref) {
    throw new Error(t('CROSS_REF_ERR_EMPTY_RANGE'))
  }

  let parsed: ReturnType<typeof deserializeRangeWithSheet>

  try {
    parsed = deserializeRangeWithSheet(ref)
  }
  catch {
    throw new Error(t('CROSS_REF_ERR_INVALID_RANGE'))
  }

  if (!isValidRange(parsed.range)) {
    throw new Error(t('CROSS_REF_ERR_INVALID_RANGE'))
  }

  const sheetName = parsed.sheetName ? unquoteSheetName(parsed.sheetName).trim() : ''

  if (!sheetName && !allowActiveSheet) {
    throw new Error(t('CROSS_REF_ERR_SHEET_REQUIRED'))
  }

  const sheet = sheetName ? workbook.getSheetByName(sheetName) : workbook.getActiveSheet()

  if (!sheet) {
    throw new Error(`${t('CROSS_REF_ERR_SHEET_NOT_FOUND')}: ${sheetName}`)
  }

  return { sheet, range: parsed.range }
}
