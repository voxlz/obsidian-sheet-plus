import type { App } from 'obsidian'
import { Modal } from 'obsidian'
import { t } from '../../lang/helpers'
import type { LinkedUsageReport } from './linked-usage'

export class LinkedUsageModal extends Modal {
  private readonly report: LinkedUsageReport

  constructor(app: App, report: LinkedUsageReport) {
    super(app)
    this.report = report
  }

  onOpen(): void {
    const { contentEl, report } = this
    contentEl.empty()

    contentEl.createEl('h3', { text: t('LINKED_USAGE_TITLE') })

    if (report.noLinks) {
      contentEl.createEl('p', { text: t('LINKED_USAGE_NO_LINKS') })
      return
    }

    contentEl.createEl('p', {
      text: t('LINKED_USAGE_SUMMARY')
        .replace('{referenced}', String(report.referenced))
        .replace('{distinct}', String(report.distinct))
        .replace('{unreferenced}', String(report.unreferenced.length)),
    })

    contentEl.createEl('p', {
      cls: 'setting-item-description',
      text: t('LINKED_USAGE_TARGETS').replace('{targets}', report.targets.join(', ')),
    })

    if (report.unreferenced.length === 0) {
      contentEl.createEl('p', { text: t('LINKED_USAGE_ALL_USED') })
    }
    else {
      const list = contentEl.createDiv({
        attr: { style: 'max-height:45vh; overflow-y:auto; border:1px solid var(--background-modifier-border); border-radius:4px;' },
      })

      for (const value of report.unreferenced) {
        list.createDiv({
          text: value,
          attr: { style: 'padding:4px 8px; border-bottom:1px solid var(--background-modifier-border);' },
        })
      }
    }

    if (report.duplicates.length > 0) {
      contentEl.createEl('p', {
        cls: 'setting-item-description',
        text: t('REF_CHECK_DUPLICATES').replace('{count}', String(report.duplicates.length)),
      })
    }
  }

  onClose(): void {
    this.contentEl.empty()
  }
}
