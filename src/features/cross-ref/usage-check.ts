import type { App, TFile } from 'obsidian'
import { TFile as TFileClass } from 'obsidian'
import type { ColumnOption } from './external-source'
import { listCandidateColumns, readWorkbook } from './external-source'
import type { ReferenceCheckResult } from './reference-check'
import { findUnreferenced } from './reference-check'

/** A persisted description of one side of a check. */
export interface SourceSpec {
  filePath: string
  kind: ColumnOption['kind']
  sheetName: string
  column: number
}

/** A pair that should be compared periodically. */
export interface UsageCheck {
  id: string
  declared: SourceSpec
  referenced: SourceSpec
}

export interface UsageCheckResult {
  check: UsageCheck
  result: ReferenceCheckResult | null
  /** True when a file or source column disappeared. */
  missing: boolean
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

export async function evaluateUsageCheck(app: App, check: UsageCheck): Promise<UsageCheckResult> {
  const declared = await resolveValues(app, check.declared)
  const referenced = await resolveValues(app, check.referenced)

  if (!declared || !referenced) {
    return { check, result: null, missing: true }
  }

  return { check, result: findUnreferenced(declared, referenced), missing: false }
}

/** Cheap change detection so a 5s poll does not re-read unchanged files. */
export function fileSignature(app: App, check: UsageCheck): string {
  const signature = (path: string) => {
    const file: TFile | null = app.vault.getAbstractFileByPath(path) instanceof TFileClass
      ? app.vault.getAbstractFileByPath(path) as TFile
      : null

    return file ? `${file.stat.mtime}:${file.stat.size}` : 'missing'
  }

  return `${signature(check.declared.filePath)}|${signature(check.referenced.filePath)}`
}

export function toUsageCheck(declared: ColumnOption, referenced: ColumnOption): UsageCheck {
  return {
    id: `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`,
    declared: toSpec(declared),
    referenced: toSpec(referenced),
  }
}

export interface UsageCheckStore {
  getChecks: () => UsageCheck[]
  setChecks: (checks: UsageCheck[]) => void
}

function sameSpec(a: SourceSpec, b: SourceSpec): boolean {
  return a.filePath === b.filePath
    && a.kind === b.kind
    && (a.kind === 'sheetNames' || (a.sheetName === b.sheetName && a.column === b.column))
}

export function sameCheck(a: UsageCheck, b: UsageCheck): boolean {
  return sameSpec(a.declared, b.declared) && sameSpec(a.referenced, b.referenced)
}
