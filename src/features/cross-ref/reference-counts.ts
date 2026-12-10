/**
 * Reference counts shown in the cell pill. The poller writes them here before
 * repainting, and the validation widget reads them while drawing.
 */
const counts = new Map<string, Map<string, number>>()

function key(unitId: string, sheetId: string): string {
  return `${unitId}|${sheetId}`
}

export function setReferenceCounts(
  unitId: string,
  sheetId: string,
  values: Record<string, number>,
): void {
  const normalized = new Map<string, number>()

  for (const [value, count] of Object.entries(values)) {
    normalized.set(value.trim().toLowerCase(), count)
  }

  counts.set(key(unitId, sheetId), normalized)
}

export function clearReferenceCounts(unitId: string, sheetId: string): void {
  counts.delete(key(unitId, sheetId))
}

export function referenceCountFor(
  unitId: string,
  sheetId: string,
  text: string,
): number | undefined {
  return counts.get(key(unitId, sheetId))?.get(text.trim().toLowerCase())
}
