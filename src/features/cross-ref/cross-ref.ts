import type { CellValue, IRange } from '@univerjs/core'
import type { FUniver } from '@univerjs/core/facade'
import type { FWorksheet } from '@univerjs/sheets/facade'
import { AddHyperLinkCommand } from '@univerjs/sheets-hyper-link'
import { serializeRange } from '@univerjs/engine-formula'
import { randomString } from '../../utils/uuid'
import { t } from '../../lang/helpers'
import { resolveRangeRef } from './range-ref'

export interface IdCell {
  value: string
  row: number
  column: number
}

/** Spreadsheet lookups are case-insensitive, so IDs are compared lowercased. */
export function normalizeId(value: string): string {
  return value.trim().toLowerCase()
}

function toId(value: CellValue | null | undefined): string | null {
  if (typeof value === 'string') {
    const trimmed = value.trim()
    return trimmed || null
  }

  if (typeof value === 'number') {
    return String(value)
  }

  return null
}

/** Read every non-empty cell of `range` as a candidate ID. */
export function collectIdCells(sheet: FWorksheet, range: IRange): IdCell[] {
  const numRows = range.endRow - range.startRow + 1
  const numColumns = range.endColumn - range.startColumn + 1
  const values = sheet.getRange(range.startRow, range.startColumn, numRows, numColumns).getValues()
  const cells: IdCell[] = []

  for (let rowOffset = 0; rowOffset < numRows; rowOffset++) {
    for (let columnOffset = 0; columnOffset < numColumns; columnOffset++) {
      const value = toId(values[rowOffset]?.[columnOffset])

      if (value) {
        cells.push({
          value,
          row: range.startRow + rowOffset,
          column: range.startColumn + columnOffset,
        })
      }
    }
  }

  return cells
}

export function buildRangeHyperLinkPayload(sheetId: string, row: number, column: number): string {
  return `#gid=${sheetId}&range=${serializeRange({ startRow: row, endRow: row, startColumn: column, endColumn: column })}`
}

/** Jump the workbook to a cell and select it. */
export function revealCell(api: FUniver, sheetId: string, row: number, column: number): void {
  const workbook = api.getActiveWorkbook()

  if (!workbook) {
    return
  }

  const sheet = workbook.getSheetBySheetId(sheetId)

  if (!sheet) {
    return
  }

  workbook.setActiveSheet(sheet)
  sheet.getRange(row, column).activate()
}

export interface LinkDeclarationsResult {
  linked: number
  unmatched: number
  failed: number
}

/** First occurrence wins so links land on the canonical declaration. */
export function buildDeclarationMap(cells: IdCell[]): Map<string, IdCell> {
  const map = new Map<string, IdCell>()

  for (const cell of cells) {
    const key = normalizeId(cell.value)

    if (!map.has(key)) {
      map.set(key, cell)
    }
  }

  return map
}

/**
 * Attach an internal link from each cell to the cell declaring its value.
 * Cells without a declaration are counted as unmatched.
 */
export async function linkIdCells(
  api: FUniver,
  unitId: string,
  subUnitId: string,
  cells: IdCell[],
  declaringSheetId: string,
  declarationByKey: Map<string, IdCell>,
): Promise<LinkDeclarationsResult> {
  let linked = 0
  let unmatched = 0
  let failed = 0

  for (const cell of cells) {
    const target = declarationByKey.get(normalizeId(cell.value))

    if (!target) {
      unmatched++
      continue
    }

    const ok = await api.executeCommand(AddHyperLinkCommand.id, {
      unitId,
      subUnitId,
      link: {
        id: randomString(12),
        row: cell.row,
        column: cell.column,
        payload: buildRangeHyperLinkPayload(declaringSheetId, target.row, target.column),
      },
    })

    if (ok) {
      linked++
    }
    else {
      failed++
    }
  }

  return { linked, unmatched, failed }
}

/**
 * Turn every selected ID into an internal link pointing at the cell that
 * declares it. Selection comes from the active range; the declaring range is
 * supplied by the user as a sheet-qualified A1 reference.
 */
export async function linkSelectedIdsToDeclarations(
  api: FUniver,
  declaringInput: string,
): Promise<LinkDeclarationsResult> {
  const workbook = api.getActiveWorkbook()

  if (!workbook) {
    throw new Error(t('CROSS_REF_ERR_NO_WORKBOOK'))
  }

  const sheet = workbook.getActiveSheet()
  const activeRange = workbook.getActiveRange()

  if (!sheet || !activeRange) {
    throw new Error(t('CROSS_REF_ERR_NO_SELECTION'))
  }

  const declaring = resolveRangeRef(workbook, declaringInput)
  const declarationByKey = buildDeclarationMap(collectIdCells(declaring.sheet, declaring.range))

  return linkIdCells(
    api,
    workbook.getId(),
    sheet.getSheetId(),
    collectIdCells(sheet, activeRange.getRange()),
    declaring.sheet.getSheetId(),
    declarationByKey,
  )
}

export interface UnreferencedReport {
  declaringSheetId: string
  sheetName: string
  /** IDs declared but never referenced, in declaring order. */
  unreferenced: IdCell[]
  /** IDs declared more than once, reported for housekeeping. */
  duplicates: IdCell[]
  totalDeclared: number
  totalDistinct: number
  referenced: number
}

/**
 * Compare a declaring range against a referencing range and report declared
 * IDs that no referencing cell mentions.
 */
export function findUnreferencedIds(
  api: FUniver,
  declaringInput: string,
  referencingInput: string,
): UnreferencedReport {
  const workbook = api.getActiveWorkbook()

  if (!workbook) {
    throw new Error(t('CROSS_REF_ERR_NO_WORKBOOK'))
  }

  const declaring = resolveRangeRef(workbook, declaringInput)
  const referencing = resolveRangeRef(workbook, referencingInput, true)

  const declared = collectIdCells(declaring.sheet, declaring.range)
  const referencedKeys = new Set(
    collectIdCells(referencing.sheet, referencing.range).map(cell => normalizeId(cell.value)),
  )

  const seen = new Map<string, IdCell>()
  const unreferenced: IdCell[] = []
  const duplicates: IdCell[] = []

  for (const cell of declared) {
    const key = normalizeId(cell.value)

    if (seen.has(key)) {
      duplicates.push(cell)
      continue
    }

    seen.set(key, cell)

    if (!referencedKeys.has(key)) {
      unreferenced.push(cell)
    }
  }

  return {
    declaringSheetId: declaring.sheet.getSheetId(),
    sheetName: declaring.sheet.getSheetName(),
    unreferenced,
    duplicates,
    totalDeclared: declared.length,
    totalDistinct: seen.size,
    referenced: seen.size - unreferenced.length,
  }
}
