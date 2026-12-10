import type { App, TFile } from 'obsidian'
import { TFile as TFileClass } from 'obsidian'
import type { ColumnOption } from './external-source'
import { findSheetByName, listCandidateColumns, rangeValues, readWorkbook } from './external-source'
import type { ReferenceCheckResult } from './reference-check'
import { findUnreferenced } from './reference-check'
import type { CrossFileBinding } from './bindings'
import { checkSelectionAgainstLinks } from './linked-usage'

/** A persisted description of one side of a check. */
export interface SourceSpec {
  filePath: string
  kind: ColumnOption['kind']
  sheetName: string
  column: number
}

export interface CheckRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/**
 * A watched rule.
 *
 * - `pair`: two explicit sources are compared.
 * - `linked`: the "referenced" side is derived from the stored cross-file
 *   bindings, so only the declaring selection is stored.
 */
export interface UsageCheck {
  id: string
  mode: 'pair' | 'linked'
  declared: SourceSpec
  referenced?: SourceSpec
  range?: CheckRange
}

export interface UsageCheckResult {
  check: UsageCheck
  result: ReferenceCheckResult | null
  missing: boolean
}

export interface UsageCheckStore {
  getChecks: () => UsageCheck[]
  setChecks: (checks: UsageCheck[]) => void
}

export function toSpec(option: ColumnOption): SourceSpec {
  return {
    filePath: option.file.path,
    kind: option.kind,
    sheetName: option.sheetName,
    column: option.column,
  }
}

export function specLabel(spec: SourceSpec): string {
  const fileName = spec.filePath.split('/').pop() ?? spec.filePath

  if (spec.kind === 'sheetNames') {
    return `${fileName} · sheet names`
  }

  return `${fileName} · ${spec.sheetName}!${columnName(spec.column)}`
}

export function checkLabel(check: UsageCheck): string {
  const declared = check.mode === 'linked' && check.range
    ? `${specLabel(check.declared)} (rows ${check.range.startRow + 1}-${check.range.endRow + 1})`
    : specLabel(check.declared)

  return check.mode === 'linked'
    ? `${declared} → linked dropdowns`
    : `${declared} → ${check.referenced ? specLabel(check.referenced) : '?'}`
}

function columnName(index: number): string {
  let letters = ''
  let remaining = index

  do {
    letters = String.fromCharCode(65 + (remaining % 26)) + letters
    remaining = Math.floor(remaining / 26) - 1
  } while (remaining >= 0)

  return letters
}

async function resolveValues(app: App, spec: SourceSpec): Promise<string[] | null> {
  const file = app.vault.getAbstractFileByPath(spec.filePath)

  if (!(file instanceof TFileClass)) {
    return null
  }

  const workbook = await readWorkbook(app, file)

  if (!workbook) {
    return null
  }

  const option = listCandidateColumns(file, workbook).find(candidate =>
    candidate.kind === spec.kind
    && (spec.kind === 'sheetNames' || (candidate.sheetName === spec.sheetName && candidate.column === spec.column)),
  )

  return option ? option.values : null
}

/** Bindings whose source column falls inside a linked check's selection. */
export function bindingsForCheck(check: UsageCheck, bindings: CrossFileBinding[]): CrossFileBinding[] {
  if (check.mode !== 'linked') {
    return []
  }

  const range = check.range
  const startColumn = range ? range.startColumn : check.declared.column
  const endColumn = range ? range.endColumn : check.declared.column

  return bindings.filter(binding =>
    binding.sourcePath === check.declared.filePath
    && binding.sourceKind !== 'sheetNames'
    && binding.sourceSheet === check.declared.sheetName
    && binding.sourceColumn >= startColumn
    && binding.sourceColumn <= endColumn,
  )
}

async function evaluateLinked(
  app: App,
  check: UsageCheck,
  bindings: CrossFileBinding[],
): Promise<UsageCheckResult> {
  const file = app.vault.getAbstractFileByPath(check.declared.filePath)

  if (!(file instanceof TFileClass)) {
    return { check, result: null, missing: true }
  }

  const workbook = await readWorkbook(app, file)

  if (!workbook) {
    return { check, result: null, missing: true }
  }

  const sheet = findSheetByName(workbook, check.declared.sheetName)

  if (!sheet) {
    return { check, result: null, missing: true }
  }

  const range = check.range ?? {
    startRow: 1,
    endRow: Math.max((sheet.rowCount ?? 1) - 1, 1),
    startColumn: check.declared.column,
    endColumn: check.declared.column,
  }

  const columns: number[] = []
  for (let column = range.startColumn; column <= range.endColumn; column++) {
    columns.push(column)
  }

  const report = await checkSelectionAgainstLinks(
    app,
    check.declared.filePath,
    check.declared.sheetName,
    columns,
    rangeValues(sheet, range),
    bindings,
  )

  return { check, result: report, missing: report.noLinks }
}

export async function evaluateUsageCheck(
  app: App,
  check: UsageCheck,
  bindings: CrossFileBinding[],
): Promise<UsageCheckResult> {
  if (check.mode === 'linked') {
    return evaluateLinked(app, check, bindings)
  }

  const declared = await resolveValues(app, check.declared)
  const referenced = check.referenced ? await resolveValues(app, check.referenced) : null

  if (!declared || !referenced) {
    return { check, result: null, missing: true }
  }

  return { check, result: findUnreferenced(declared, referenced), missing: false }
}

function signatureOf(app: App, path: string): string {
  const found = app.vault.getAbstractFileByPath(path)
  const file: TFile | null = found instanceof TFileClass ? found : null

  return file ? `${file.stat.mtime}:${file.stat.size}` : 'missing'
}

/** Cheap change detection so a 5s poll does not re-read unchanged files. */
export function fileSignature(app: App, check: UsageCheck, bindings: CrossFileBinding[]): string {
  const paths = new Set<string>([check.declared.filePath])

  if (check.mode === 'linked') {
    for (const binding of bindingsForCheck(check, bindings)) {
      paths.add(binding.targetPath)
    }
  }
  else if (check.referenced) {
    paths.add(check.referenced.filePath)
  }

  return [...paths].sort().map(path => `${path}=${signatureOf(app, path)}`).join('|')
}

function sameSpec(a: SourceSpec, b: SourceSpec): boolean {
  return a.filePath === b.filePath
    && a.kind === b.kind
    && (a.kind === 'sheetNames' || (a.sheetName === b.sheetName && a.column === b.column))
}

function sameRange(a?: CheckRange, b?: CheckRange): boolean {
  if (!a || !b) {
    return a === b
  }

  return a.startRow === b.startRow && a.endRow === b.endRow
    && a.startColumn === b.startColumn && a.endColumn === b.endColumn
}

export function sameCheck(a: UsageCheck, b: UsageCheck): boolean {
  if (a.mode !== b.mode || !sameSpec(a.declared, b.declared)) {
    return false
  }

  if (a.mode === 'linked') {
    return sameRange(a.range, b.range)
  }

  return !!a.referenced && !!b.referenced && sameSpec(a.referenced, b.referenced)
}

export function toUsageCheck(declared: ColumnOption, referenced: ColumnOption): UsageCheck {
  return {
    id: newId(),
    mode: 'pair',
    declared: toSpec(declared),
    referenced: toSpec(referenced),
  }
}

export function toLinkedCheck(spec: SourceSpec, range: CheckRange): UsageCheck {
  return { id: newId(), mode: 'linked', declared: spec, range }
}

function newId(): string {
  return `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`
}
