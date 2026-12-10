import type { App } from 'obsidian'
import { Modal, Setting } from 'obsidian'
import type { IdCell, UnreferencedReport } from './cross-ref'
import { t } from '../../lang/helpers'

export interface PromptField {
  label: string
  value?: string
  placeholder?: string
}

export interface PromptModalOptions {
  title: string
  description?: string
  fields: PromptField[]
  submitText: string
  onSubmit: (values: string[]) => void
}

/** Minimal multi-field prompt so the commands can stay configuration-free. */
export class TextPromptModal extends Modal {
  private readonly options: PromptModalOptions
  private readonly inputs: HTMLInputElement[] = []

  constructor(app: App, options: PromptModalOptions) {
    super(app)
    this.options = options
  }

  onOpen(): void {
    const { contentEl, options } = this

    contentEl.createEl('h3', { text: options.title })

    if (options.description) {
      contentEl.createEl('p', { text: options.description, cls: 'setting-item-description' })
    }

    for (const field of options.fields) {
      new Setting(contentEl)
        .setName(field.label)
        .addText((text) => {
          text
            .setPlaceholder(field.placeholder ?? '')
            .setValue(field.value ?? '')
          this.inputs.push(text.inputEl)
          text.inputEl.addEventListener('keydown', (event) => {
            if (event.key === 'Enter') {
              event.preventDefault()
              this.submit()
            }
          })
        })
    }

    const buttonRow = contentEl.createDiv({ cls: 'modal-button-container' })
    buttonRow.createEl('button', { text: options.submitText, cls: 'mod-cta' }).addEventListener('click', () => this.submit())

    window.setTimeout(() => this.inputs[0]?.focus(), 0)
  }

  onClose(): void {
    this.contentEl.empty()
  }

  private submit(): void {
    const values = this.inputs.map(input => input.value)
    this.close()
    this.options.onSubmit(values)
  }
}

/**
 * Show which declared IDs are never referenced. Rows are clickable so the
 * report can be used to jump straight to the orphaned declaration.
 */
export class UnreferencedReportModal extends Modal {
  private readonly report: UnreferencedReport
  private readonly onReveal: (cell: IdCell) => void

  constructor(app: App, report: UnreferencedReport, onReveal: (cell: IdCell) => void) {
    super(app)
    this.report = report
    this.onReveal = onReveal
  }

  onOpen(): void {
    const { contentEl, report } = this

    contentEl.addClass('sheet-plus-cross-ref-report')
    contentEl.createEl('h3', { text: t('CROSS_REF_REPORT_TITLE') })

    contentEl.createEl('p', {
      cls: 'setting-item-description',
      text: t('CROSS_REF_REPORT_SUMMARY')
        .replace('{sheet}', report.sheetName)
        .replace('{total}', String(report.totalDistinct))
        .replace('{referenced}', String(report.referenced))
        .replace('{unreferenced}', String(report.unreferenced.length)),
    })

    if (report.unreferenced.length === 0) {
      contentEl.createEl('p', { text: t('CROSS_REF_REPORT_NONE') })
    }
    else {
      const list = contentEl.createDiv({
        attr: { style: 'max-height: 55vh; overflow-y: auto; border: 1px solid var(--background-modifier-border); border-radius: 4px;' },
      })

      for (const cell of report.unreferenced) {
        const rowButton = list.createEl('button', {
          text: cell.value,
          attr: {
            style: 'display: block; width: 100%; text-align: left; padding: 6px 10px; background: transparent; border: none; border-bottom: 1px solid var(--background-modifier-border); cursor: pointer;',
          },
        })
        rowButton.addEventListener('click', () => {
          this.close()
          this.onReveal(cell)
        })
      }
    }

    if (report.duplicates.length > 0) {
      contentEl.createEl('p', {
        cls: 'setting-item-description',
        text: t('CROSS_REF_REPORT_DUPLICATES').replace('{count}', String(report.duplicates.length)),
      })
    }
  }

  onClose(): void {
    this.contentEl.empty()
  }
}
