import type { IRange } from '@univerjs/core'
import type { FWorksheet } from '@univerjs/sheets/facade'

/** Text of a live cell, including formatted (rich text) cells. */
function liveCellText(value: unknown): string | null {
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

/** Non-empty text values inside a live selection. */
export function liveRangeValues(sheet: FWorksheet, range: IRange): string[] {
  const numRows = range.endRow - range.startRow + 1
  const numColumns = range.endColumn - range.startColumn + 1
  const values = sheet.getRange(range.startRow, range.startColumn, numRows, numColumns).getValues(true)
  const out: string[] = []

  for (const row of values ?? []) {
    for (const cell of row ?? []) {
      const text = liveCellText(cell)
      if (text) {
        out.push(text)
      }
    }
  }

  return out
}
