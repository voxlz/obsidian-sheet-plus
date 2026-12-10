import type { ICellData, IRange, IWorkbookData, IWorksheetData } from '@univerjs/core'
import type { App, TFile } from 'obsidian'
import { toStoreState } from '../../services/utils'

export interface ColumnOption {
  file: TFile
  /** `column` reads a data column; `sheetNames` lists the file's sheet names. */
  kind: 'column' | 'sheetNames'
  sheetName: string
  column: number
  columnLetter: string
  header: string
  values: string[]
}

export function columnLetter(index: number): string {
  let letters = ''
  let remaining = index

  do {
    letters = String.fromCharCode(65 + (remaining % 26)) + letters
    remaining = Math.floor(remaining / 26) - 1
  } while (remaining >= 0)

  return letters
}

export async function readWorkbook(app: App, file: TFile): Promise<IWorkbookData | null> {
  const content = await app.vault.read(file)
  const state = toStoreState(content, file.path)
  const workbook = state?.sheet

  if (!workbook || typeof workbook !== 'object' || !workbook.sheets) {
    return null
  }

  return workbook
}

/** Visible sheet names of a workbook, in sheet order. */
export function sheetNames(workbook: IWorkbookData): string[] {
  const names: string[] = []

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets)) {
    const sheet = workbook.sheets[sheetId]

    const hidden = sheet?.hidden as unknown
    const isHidden = hidden === 1 || hidden === 'hidden' || hidden === 'veryHidden'

    if (sheet?.name && !isHidden) {
      names.push(sheet.name)
    }
  }

  return names
}

export function findSheetByName(workbook: IWorkbookData, name: string): Partial<IWorksheetData> | null {
  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets)) {
    const sheet = workbook.sheets[sheetId]

    if (sheet && sheet.name === name) {
      return sheet
    }
  }

  return null
}

/**
 * Non-empty values of a column, in row order. The first row is skipped by
 * default because it is conventionally the header.
 */
export function columnValues(sheet: Partial<IWorksheetData>, column: number, skipHeaderRow = true): string[] {
  const cellData = sheet.cellData

  if (!cellData) {
    return []
  }

  const rows = Object.keys(cellData).map(Number).sort((a, b) => a - b)
  const values: string[] = []

  for (const row of rows) {
    if (skipHeaderRow && row === 0) {
      continue
    }

    const text = cellText(cellData[row]?.[column])

    if (text) {
      values.push(text)
    }
  }

  return values
}

function cellText(cell: ICellData | undefined): string | null {
  const value = cell?.v

  if (typeof value === 'string') {
    const trimmed = value.trim()
    if (trimmed) {
      return trimmed
    }
  }

  if (typeof value === 'number' || typeof value === 'boolean') {
    return String(value)
  }

  // Formatted cells store their text as rich text and carry no `v` at all.
  const stream = cell?.p?.body?.dataStream

  if (typeof stream === 'string') {
    const text = stream.replace(/[\r\n]+$/, '').trim()
    if (text) {
      return text
    }
  }

  return null
}

/**
 * Every non-empty column in the workbook, treated as a candidate list.
 * The first row is assumed to be a header and is excluded from the values,
 * matching how the XREF marker behaves.
 */
/** Non-empty values inside a rectangle of a stored sheet. */
export function rangeValues(sheet: Partial<IWorksheetData>, range: IRange): string[] {
  const cellData = sheet.cellData
  const out: string[] = []

  if (!cellData) {
    return out
  }

  for (let row = range.startRow; row <= range.endRow; row++) {
    for (let column = range.startColumn; column <= range.endColumn; column++) {
      const text = cellText(cellData[row]?.[column])
      if (text) {
        out.push(text)
      }
    }
  }

  return out
}

export function describeOption(option: ColumnOption, sheetNamesLabel: string): string {
  if (option.kind === 'sheetNames') {
    return `${sheetNamesLabel} — ${option.values.length}`
  }

  const header = option.header ? ` (${option.header})` : ''
  return `${option.sheetName} · ${option.columnLetter}${header} — ${option.values.length}`
}

export function listCandidateColumns(file: TFile, workbook: IWorkbookData): ColumnOption[] {
  const options: ColumnOption[] = []
  const names = sheetNames(workbook)

  if (names.length > 0) {
    options.push({
      file,
      kind: 'sheetNames',
      sheetName: '',
      column: -1,
      columnLetter: '',
      header: '',
      values: names,
    })
  }

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets)) {
    const sheet = workbook.sheets[sheetId]

    if (!sheet?.cellData) {
      continue
    }

    const rows = Object.keys(sheet.cellData).map(Number)
    const columns = new Set<number>()

    for (const row of rows) {
      for (const column of Object.keys(sheet.cellData[row] ?? {})) {
        columns.add(Number(column))
      }
    }

    for (const column of [...columns].sort((a, b) => a - b)) {
      const values = columnValues(sheet, column)

      if (values.length === 0) {
        continue
      }

      options.push({
        file,
        kind: 'column',
        sheetName: sheet.name ?? sheetId,
        column,
        columnLetter: columnLetter(column),
        header: cellText(sheet.cellData[0]?.[column]) ?? '',
        values,
      })
    }
  }

  return options
}
