import type { ICellData, IWorkbookData } from '@univerjs/core'
import type { App, TFile } from 'obsidian'
import { toStoreState } from '../../services/utils'

export interface ColumnOption {
  file: TFile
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

/** Sheet files are `.sheet` (big sheets) or `.univer.md`. */
export function isSheetFile(file: TFile): boolean {
  return file.extension === 'sheet' || file.name.endsWith('.univer.md')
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

function cellText(cell: ICellData | undefined): string | null {
  const value = cell?.v

  if (typeof value === 'string') {
    const trimmed = value.trim()
    return trimmed || null
  }

  if (typeof value === 'number' || typeof value === 'boolean') {
    return String(value)
  }

  return null
}

/**
 * Every non-empty column in the workbook, treated as a candidate list.
 * The first row is assumed to be a header and is excluded from the values,
 * matching how the XREF marker behaves.
 */
export function listCandidateColumns(file: TFile, workbook: IWorkbookData): ColumnOption[] {
  const options: ColumnOption[] = []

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
      const values: string[] = []

      for (const row of rows.sort((a, b) => a - b)) {
        if (row === 0) {
          continue
        }

        const text = cellText(sheet.cellData[row]?.[column])

        if (text) {
          values.push(text)
        }
      }

      if (values.length === 0) {
        continue
      }

      options.push({
        file,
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
