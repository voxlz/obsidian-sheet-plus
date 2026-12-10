import type { FUniver } from '@univerjs/core/facade'
import type { App } from 'obsidian'
import { Modal, Notice } from 'obsidian'
import { serializeRange } from '@univerjs/engine-formula'
import { t } from '../../lang/helpers'
import type { BindingStore, CrossFileBinding } from './bindings'
import { clearBindingValidation, describeSource, refreshBindings, removeBinding } from './bindings'
import { getPathForUniverApi } from './univer-registry'
import type { UsageCheckStore } from './usage-check'
import { checkLabel } from './usage-check'
import { clearReferenceRule } from './reference-rule'

interface Row {
  binding: CrossFileBinding
  sheetName: string
  rangeLabel: string
}

/**
 * Our own management view for cross-file dropdowns.
 *
 * Univer's data-validation panel cannot be extended, so linked rules are listed
 * here instead: read-only, with the source of each list and explicit actions.
 */
export class LinkedDropdownsModal extends Modal {
  private readonly api: FUniver
  private readonly store: BindingStore
  private readonly checkStore: UsageCheckStore
  private readonly targetPath: string
  private rows: Row[] = []

  constructor(
    app: App,
    api: FUniver,
    store: BindingStore,
    checkStore: UsageCheckStore,
    targetPath: string,
  ) {
    super(app)
    this.api = api
    this.store = store
    this.checkStore = checkStore
    this.targetPath = targetPath
  }

  onOpen(): void {
    this.render()
  }

  onClose(): void {
    this.contentEl.empty()
  }

  private collectRows(): Row[] {
    const workbook = this.api.getActiveWorkbook()
    const rows: Row[] = []

    for (const binding of this.store.getBindings()) {
      if (binding.targetPath !== this.targetPath) {
        continue
      }

      const sheet = workbook?.getSheetBySheetId(binding.sheetId)
      rows.push({
        binding,
        sheetName: sheet?.getSheetName() ?? t('LINKED_PANEL_UNKNOWN_SHEET'),
        rangeLabel: serializeRange(binding.range),
      })
    }

    return rows
  }

  private render(): void {
    const { contentEl } = this
    contentEl.empty()
    contentEl.addClass('sheet-plus-linked-panel')

    this.rows = this.collectRows()

    contentEl.createEl('h3', { text: t('LINKED_PANEL_TITLE') })
    contentEl.createEl('p', {
      cls: 'setting-item-description',
      text: t('LINKED_PANEL_DESC'),
    })

    if (this.rows.length === 0) {
      contentEl.createEl('p', { text: t('LINKED_PANEL_EMPTY') })
    }

    if (this.rows.length > 0) {
      const list = contentEl.createDiv({
        attr: { style: 'max-height: 45vh; overflow-y: auto; border: 1px solid var(--background-modifier-border); border-radius: 4px;' },
      })

      for (const row of this.rows) {
        this.renderRow(list, row)
      }
    }

    const footer = contentEl.createDiv({
      attr: { style: 'display: flex; gap: 8px; margin-top: 12px;' },
    })

    const refreshAll = footer.createEl('button', { text: t('LINKED_PANEL_REFRESH_ALL'), cls: 'mod-cta' })
    refreshAll.addEventListener('click', () => {
      void refreshBindings(this.app, this.api, this.targetPath, this.store.getBindings())
        .then((summary) => {
          new Notice(t('LINKED_PANEL_REFRESHED').replace('{updated}', String(summary.updated)))
          this.render()
        })
    })

    this.renderValidationRules(contentEl)
  }

  private renderValidationRules(parent: HTMLElement): void {
    const checks = this.checkStore.getChecks().filter(check => check.declared.filePath === this.targetPath)

    if (checks.length === 0) {
      return
    }

    parent.createEl('h4', { text: t('LINKED_PANEL_RULES_TITLE') })

    for (const check of checks) {
      const row = parent.createDiv({
        attr: { style: 'display:flex; justify-content:space-between; align-items:center; gap:8px; padding:4px 0;' },
      })
      row.createDiv({ cls: 'setting-item-description', text: checkLabel(check) })
      row.createEl('button', { text: t('LINKED_PANEL_UNLINK') }).addEventListener('click', () => {
        const sheet = this.api.getActiveWorkbook()?.getSheetByName(check.declared.sheetName)

        if (sheet && check.range) {
          clearReferenceRule(this.api, sheet.getSheetId(), check.range)
        }

        this.checkStore.setChecks(this.checkStore.getChecks().filter(item => item.id !== check.id))
        this.render()
      })
    }
  }

  private renderRow(parent: HTMLElement, row: Row): void {
    const container = parent.createDiv({
      attr: {
        style: 'padding: 8px 10px; border-bottom: 1px solid var(--background-modifier-border);',
      },
    })

    const title = container.createDiv({
      attr: { style: 'font-weight: 600; display: flex; align-items: center; gap: 6px;' },
    })
    title.createSpan({
      text: t('LINKED_PANEL_BADGE'),
      attr: {
        style: 'font-size: 10px; letter-spacing: .04em; text-transform: uppercase; padding: 1px 6px; border-radius: 999px; background: var(--interactive-accent); color: var(--text-on-accent);',
      },
    })
    title.createSpan({ text: `${row.sheetName}!${row.rangeLabel}` })

    if (row.binding.multiple) {
      title.createSpan({
        text: t('LINKED_PANEL_MULTI'),
        attr: {
          style: 'font-size: 10px; letter-spacing: .04em; text-transform: uppercase; padding: 1px 6px; border-radius: 999px; background: var(--background-modifier-border);',
        },
      })
    }

    container.createDiv({
      cls: 'setting-item-description',
      text: t('LINKED_PANEL_SOURCE').replace('{source}', describeSource(row.binding)),
    })

    const actions = container.createDiv({ attr: { style: 'display: flex; gap: 6px; margin-top: 6px;' } })

    actions.createEl('button', { text: t('LINKED_PANEL_REVEAL') }).addEventListener('click', () => {
      this.api.getActiveWorkbook()?.getSheetBySheetId(row.binding.sheetId)
        ?.getRange(row.binding.range).activate()
      this.close()
    })

    actions.createEl('button', { text: t('LINKED_PANEL_REFRESH') }).addEventListener('click', () => {
      void refreshBindings(this.app, this.api, this.targetPath, [row.binding])
        .then((summary) => {
          new Notice(t('LINKED_PANEL_REFRESHED').replace('{updated}', String(summary.updated)))
          this.render()
        })
    })

    actions.createEl('button', {
      text: t('LINKED_PANEL_UNLINK'),
      cls: 'mod-warning',
    }).addEventListener('click', () => {
      clearBindingValidation(this.api, row.binding)
      this.store.setBindings(removeBinding(this.store.getBindings(), row.binding))
      new Notice(t('LINKED_PANEL_UNLINKED'))
      this.render()
    })
  }
}
