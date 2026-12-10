export interface ReferenceCheckResult {
  /** Number of non-empty declared values. */
  totalDeclared: number
  /** Declared values after case-insensitive de-duplication. */
  distinct: number
  /** Distinct values that appear at least once in the referencing list. */
  referenced: number
  /** Distinct values that never appear in the referencing list. */
  unreferenced: string[]
  /** Declared values that occur more than once. */
  duplicates: string[]
}

function key(value: string): string {
  return value.trim().toLowerCase()
}

/**
 * Compare a declaring value list against a referencing one.
 * Matching is case-insensitive, like spreadsheet lookups.
 */
export function findUnreferenced(declared: string[], referenced: string[]): ReferenceCheckResult {
  const referencedKeys = new Set(referenced.map(key).filter(Boolean))
  const seen = new Map<string, string>()
  const unreferenced: string[] = []
  const duplicates: string[] = []
  let totalDeclared = 0

  for (const raw of declared) {
    const value = raw.trim()

    if (!value) {
      continue
    }

    totalDeclared++

    const id = key(value)

    if (seen.has(id)) {
      duplicates.push(value)
      continue
    }

    seen.set(id, value)

    if (!referencedKeys.has(id)) {
      unreferenced.push(value)
    }
  }

  return {
    totalDeclared,
    distinct: seen.size,
    referenced: seen.size - unreferenced.length,
    unreferenced,
    duplicates,
  }
}
