import type { App } from 'obsidian'
import { Notice } from 'obsidian'
import type { FUniver } from '@univerjs/core/facade'
import { serializeRangeWithSheet } from '@univerjs/engine-formula'
import { t } from '../../lang/helpers'
import { findUnreferencedIds, linkSelectedIdsToDeclarations, revealCell } from './cross-ref'
import { applyAllXrefDirectives } from './xref'
import { TextPromptModal, UnreferencedReportModal } from './modals'

/** Current selection as a sheet-qualified A1 reference, used to prefill prompts. */
function describeSelection(api: FUniver): string {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()
  const activeRange = workbook?.getActiveRange()

  if (!sheet || !activeRange) {
    return ''
  }

  return serializeRangeWithSheet(sheet.getSheetName(), activeRange.getRange())
}

function reportError(error: unknown): void {
  const message = error instanceof Error ? error.message : String(error)
  new Notice(message)
}

/** True when the facade still points at a live workbook. */
export function hasActiveWorkbook(api: FUniver | null): api is FUniver {
  if (!api) {
    return false
  }

  try {
    return !!api.getActiveWorkbook()
  }
  catch {
    // A disposed instance throws instead of returning null.
    return false
  }
}

export function openLinkDeclarationsModal(app: App, api: FUniver): void {
  new TextPromptModal(app, {
    title: t('CROSS_REF_LINK_TITLE'),
    description: t('CROSS_REF_LINK_DESC'),
    fields: [
      {
        label: t('CROSS_REF_DECLARING_FIELD'),
        placeholder: 'Projects!A2:A100',
      },
    ],
    submitText: t('CROSS_REF_LINK_SUBMIT'),
    onSubmit: ([declaring]) => {
      void linkSelectedIdsToDeclarations(api, declaring)
        .then((result) => {
          new Notice(
            t('CROSS_REF_LINK_RESULT')
              .replace('{linked}', String(result.linked))
              .replace('{unmatched}', String(result.unmatched))
              .replace('{failed}', String(result.failed)),
          )
        })
        .catch(reportError)
    },
  }).open()
}

export function openUnreferencedReportModal(app: App, api: FUniver): void {
  new TextPromptModal(app, {
    title: t('CROSS_REF_ORPHAN_TITLE'),
    description: t('CROSS_REF_ORPHAN_DESC'),
    fields: [
      {
        label: t('CROSS_REF_DECLARING_FIELD'),
        placeholder: 'Projects!A2:A100',
      },
      {
        label: t('CROSS_REF_REFERENCING_FIELD'),
        value: describeSelection(api),
        placeholder: 'Tasks!C2:C500',
      },
    ],
    submitText: t('CROSS_REF_ORPHAN_SUBMIT'),
    onSubmit: ([declaring, referencing]) => {
      try {
        const report = findUnreferencedIds(api, declaring, referencing)
        const sheetId = report.declaringSheetId

        new UnreferencedReportModal(app, report, cell => revealCell(api, sheetId, cell.row, cell.column)).open()
      }
      catch (error) {
        reportError(error)
      }
    },
  }).open()
}

/**
 * Apply every `=XREF(Sheet!Column)` directive in the active sheet: the column
 * below each directive gets a dropdown validation sourced from the declaring
 * column, and existing values are linked to their declaration.
 */
export function applyXrefInActiveSheet(api: FUniver): void {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()

  if (!workbook || !sheet) {
    new Notice(t('CROSS_REF_ERR_NO_WORKBOOK'))
    return
  }

  void applyAllXrefDirectives(api, sheet)
    .then((result) => {
      if (result.directives === 0) {
        new Notice(t('CROSS_REF_APPLY_NONE'))
        return
      }

      new Notice(
        t('CROSS_REF_APPLY_RESULT')
          .replace('{directives}', String(result.directives))
          .replace('{linked}', String(result.linked))
          .replace('{unmatched}', String(result.unmatched)),
      )
    })
    .catch(reportError)
}
