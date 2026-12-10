import type { App, EventRef, TFile } from 'obsidian'
import { Modal, Notice, TFile as TFileClass } from 'obsidian'
import { t } from '../../lang/helpers'
import type { ColumnOption } from './external-source'
import { describeOption, listCandidateColumns, readWorkbook } from './external-source'
import type { ReferenceCheckResult } from './reference-check'
import { findUnreferenced } from './reference-check'
import type { SourceSpec, UsageCheckStore } from './usage-check'
import { sameCheck, specLabel, toUsageCheck } from './usage-check'

/**
 * One panel, two sources: what is declared, and where it should be referenced.
 * Reports declared values that never appear on the referencing side.
 */
export class ReferenceCheckModal extends Modal {
  private readonly isSheetFile: (file: TFile) => boolean
  private readonly store: UsageCheckStore
  private currentPair: { declared: ColumnOption, referenced: ColumnOption } | null = null
  private selection: { declared: SourceSpec, referenced: SourceSpec } | null = null
  private refreshTimer: number | null = null
  private vaultRef: EventRef | null = null
  private files: TFile[] = []
  private declaredOptions: ColumnOption[] = []
  private referencedOptions: ColumnOption[] = []

  private declaredFileEl!: HTMLSelectElement
  private declaredSourceEl!: HTMLSelectElement
  private referencedFileEl!: HTMLSelectElement
  private referencedSourceEl!: HTMLSelectElement
  private resultEl!: HTMLElement
  private watchedEl!: HTMLElement

  constructor(app: App, isSheetFile: (file: TFile) => boolean, store: UsageCheckStore) {
    super(app)
    this.isSheetFile = isSheetFile
    this.store = store
  }

  onOpen(): void {
    void this.render()
  }

  onClose(): void {
    if (this.refreshTimer !== null) {
      window.clearTimeout(this.refreshTimer)
      this.refreshTimer = null
    }

    if (this.vaultRef) {
      this.app.vault.offref(this.vaultRef)
      this.vaultRef = null
    }

    this.contentEl.empty()
  }

  /** Re-run whenever one of the two selected files is saved. */
  private watchVault(): void {
    if (this.vaultRef) {
      return
    }

    this.vaultRef = this.app.vault.on('modify', (file) => {
      if (!this.selection) {
        return
      }

      const paths = [this.selection.declared.filePath, this.selection.referenced.filePath]

      if (!paths.includes(file.path)) {
        return
      }

      const selection = this.selection

      if (this.refreshTimer !== null) {
        window.clearTimeout(this.refreshTimer)
      }

      this.refreshTimer = window.setTimeout(() => {
        this.refreshTimer = null
        void this.evaluate(selection)
      }, 600)
    })
  }

  private async render(): Promise<void> {
    const { contentEl, app } = this
    contentEl.empty()

    contentEl.createEl('h3', { text: t('REF_CHECK_TITLE') })
    contentEl.createEl('p', { cls: 'setting-item-description', text: t('REF_CHECK_DESC') })

    this.files = app.vault.getFiles().filter(this.isSheetFile).sort((a, b) => a.path.localeCompare(b.path))

    if (this.files.length === 0) {
      contentEl.createEl('p', { text: t('CROSS_FILE_NO_FILES') })
      return
    }

    const declared = this.buildSourceRow(contentEl, t('REF_CHECK_DECLARED'))
    this.declaredFileEl = declared.fileEl
    this.declaredSourceEl = declared.sourceEl

    const referenced = this.buildSourceRow(contentEl, t('REF_CHECK_REFERENCED'))
    this.referencedFileEl = referenced.fileEl
    this.referencedSourceEl = referenced.sourceEl

    const actions = contentEl.createDiv({ attr: { style: 'display:flex; gap:8px; margin-top:12px;' } })
    actions.createEl('button', { text: t('REF_CHECK_RUN'), cls: 'mod-cta' })
      .addEventListener('click', () => this.run())

    this.resultEl = contentEl.createDiv({ attr: { style: 'margin-top:12px;' } })
    this.watchedEl = contentEl.createDiv({ attr: { style: 'margin-top:12px;' } })
    this.renderWatchedChecks()
    this.watchVault()

    await Promise.all([
      this.populateFileSelect(this.declaredFileEl),
      this.populateFileSelect(this.referencedFileEl),
    ])

    await this.reloadOptions('declared')
    await this.reloadOptions('referenced')

    this.declaredFileEl.addEventListener('change', () => void this.reloadOptions('declared'))
    this.referencedFileEl.addEventListener('change', () => void this.reloadOptions('referenced'))
  }

  private buildSourceRow(parent: HTMLElement, label: string): {
    fileEl: HTMLSelectElement
    sourceEl: HTMLSelectElement
  } {
    const section = parent.createDiv({ attr: { style: 'margin-top:10px;' } })
    section.createDiv({ text: label, attr: { style: 'font-weight:600; margin-bottom:4px;' } })

    const row = section.createDiv({ attr: { style: 'display:flex; gap:8px;' } })
    const fileEl = row.createEl('select', { attr: { style: 'flex:1;' } })
    const sourceEl = row.createEl('select', { attr: { style: 'flex:1;' } })

    return { fileEl, sourceEl }
  }

  private async populateFileSelect(select: HTMLSelectElement): Promise<void> {
    for (const [index, file] of this.files.entries()) {
      const option = select.createEl('option', { text: file.path })
      option.value = String(index)
    }
  }

  private async reloadOptions(side: 'declared' | 'referenced'): Promise<void> {
    const fileEl = side === 'declared' ? this.declaredFileEl : this.referencedFileEl
    const sourceEl = side === 'declared' ? this.declaredSourceEl : this.referencedSourceEl
    const file = this.files[Number(fileEl.value)]

    sourceEl.empty()

    if (!file) {
      return
    }

    try {
      const workbook = await readWorkbook(this.app, file)

      if (!workbook) {
        sourceEl.createEl('option', { text: t('CROSS_FILE_UNREADABLE').replace('{file}', file.path) })
        return
      }

      const options = listCandidateColumns(file, workbook)
      const label = t('CROSS_FILE_SHEET_NAMES')

      if (side === 'declared') {
        this.declaredOptions = options
      }
      else {
        this.referencedOptions = options
      }

      for (const [index, option] of options.entries()) {
        const optionEl = sourceEl.createEl('option', { text: describeOption(option, label) })
        optionEl.value = String(index)
      }
    }
    catch (error) {
      new Notice(error instanceof Error ? error.message : String(error))
    }
  }

  private run(): void {
    const declared = this.declaredOptions[Number(this.declaredSourceEl.value)]
    const referenced = this.referencedOptions[Number(this.referencedSourceEl.value)]

    if (!declared || !referenced) {
      new Notice(t('REF_CHECK_PICK_BOTH'))
      return
    }

    this.currentPair = { declared, referenced }
    this.selection = {
      declared: toSpec(declared),
      referenced: toSpec(referenced),
    }

    void this.evaluate(this.selection)
  }

  /** Re-read both sides and re-render, so the result tracks saved changes. */
  private async evaluate(selection: { declared: SourceSpec, referenced: SourceSpec }): Promise<void> {
    try {
      const declared = await resolveSpec(this.app, selection.declared)
      const referenced = await resolveSpec(this.app, selection.referenced)

      if (!declared || !referenced) {
        this.resultEl.empty()
        this.resultEl.createEl('p', { text: t('REF_CHECK_SOURCE_GONE') })
        return
      }

      this.renderResult(
        findUnreferenced(declared.values, referenced.values),
        `${declared.file.basename} · ${describeOption(declared, t('CROSS_FILE_SHEET_NAMES'))}`,
        `${referenced.file.basename} · ${describeOption(referenced, t('CROSS_FILE_SHEET_NAMES'))}`,
      )
    }
    catch (error) {
      new Notice(error instanceof Error ? error.message : String(error))
    }
  }

  private renderResult(result: ReferenceCheckResult, declaredLabel: string, referencedLabel: string): void {
    const { resultEl } = this
    resultEl.empty()

    resultEl.createEl('p', {
      text: t('REF_CHECK_SUMMARY')
        .replace('{referenced}', String(result.referenced))
        .replace('{distinct}', String(result.distinct))
        .replace('{unreferenced}', String(result.unreferenced.length)),
    })
    resultEl.createEl('p', { cls: 'setting-item-description', text: `${declaredLabel} → ${referencedLabel}` })

    if (result.unreferenced.length === 0) {
      resultEl.createEl('p', { text: t('REF_CHECK_ALL_USED') })
    }
    else {
      const list = resultEl.createDiv({
        attr: { style: 'max-height:40vh; overflow-y:auto; border:1px solid var(--background-modifier-border); border-radius:4px;' },
      })

      for (const value of result.unreferenced) {
        list.createDiv({
          text: value,
          attr: { style: 'padding:4px 8px; border-bottom:1px solid var(--background-modifier-border);' },
        })
      }
    }

    if (result.duplicates.length > 0) {
      resultEl.createEl('p', {
        cls: 'setting-item-description',
        text: t('REF_CHECK_DUPLICATES').replace('{count}', String(result.duplicates.length)),
      })
    }

    if (this.currentPair) {
      const pair = this.currentPair
      const actions = resultEl.createDiv({ attr: { style: 'display:flex; gap:8px; margin-top:8px;' } })
      actions.createEl('button', { text: t('REF_CHECK_WATCH'), cls: 'mod-cta' })
        .addEventListener('click', () => this.watchCurrentPair(pair))
    }
  }

  private watchCurrentPair(pair: { declared: ColumnOption, referenced: ColumnOption }): void {
    const check = toUsageCheck(pair.declared, pair.referenced)
    const existing = this.store.getChecks()

    if (existing.some(item => sameCheck(item, check))) {
      new Notice(t('REF_CHECK_ALREADY_WATCHED'))
      return
    }

    this.store.setChecks([...existing, check])
    new Notice(t('REF_CHECK_WATCHED'))
    this.renderWatchedChecks()
  }

  private renderWatchedChecks(): void {
    const host = this.watchedEl
    host.empty()

    const checks = this.store.getChecks()

    if (checks.length === 0) {
      return
    }

    host.createEl('h4', { text: t('REF_CHECK_WATCHED_TITLE') })

    for (const check of checks) {
      const row = host.createDiv({
        attr: { style: 'display:flex; justify-content:space-between; align-items:center; gap:8px; padding:4px 0;' },
      })
      row.createDiv({
        cls: 'setting-item-description',
        text: `${specLabel(check.declared)} → ${specLabel(check.referenced)}`,
      })
      row.createEl('button', { text: t('REF_CHECK_UNWATCH') }).addEventListener('click', () => {
        this.store.setChecks(this.store.getChecks().filter(item => item.id !== check.id))
        this.renderWatchedChecks()
      })
    }
  }
}

function toSpec(option: ColumnOption): SourceSpec {
  return {
    filePath: option.file.path,
    kind: option.kind,
    sheetName: option.sheetName,
    column: option.column,
  }
}

async function resolveSpec(app: App, spec: SourceSpec): Promise<ColumnOption | null> {
  const file = app.vault.getAbstractFileByPath(spec.filePath)

  if (!(file instanceof TFileClass)) {
    return null
  }

  const workbook = await readWorkbook(app, file)

  if (!workbook) {
    return null
  }

  const options = listCandidateColumns(file, workbook)

  return options.find(option =>
    option.kind === spec.kind
    && (spec.kind === 'sheetNames' || (option.sheetName === spec.sheetName && option.column === spec.column)),
  ) ?? null
}
