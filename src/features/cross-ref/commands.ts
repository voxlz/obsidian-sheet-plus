import type { App } from 'obsidian'
import { Notice } from 'obsidian'
import type { FUniver } from '@univerjs/core/facade'
import { serializeRangeWithSheet } from '@univerjs/engine-formula'
import { t } from '../../lang/helpers'
import { findUnreferencedIds, linkSelectedIdsToDeclarations, revealCell } from './cross-ref'
import { applyAllXrefDirectives } from './xref'
import { isSheetFile, listCandidateColumns, readWorkbook } from './external-source'
import type { ColumnOption } from './external-source'
import { ColumnPicker, SheetFilePicker } from './pickers'
import { DataValidationErrorStyle } from '@univerjs/core'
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

/**
 * Cross-file dropdown: pick a sheet file, then a column in it, and the current
 * selection gets a list validation built from that column's values.
 *
 * Univer cannot reference a sheet in another workbook, so the list is a
 * snapshot taken when the command runs; re-run it to refresh.
 */
export function openExternalListPicker(app: App, api: FUniver): void {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()

  if (!workbook || !sheet || !api.getActiveWorkbook()?.getActiveRange()) {
    new Notice(t('CROSS_REF_ERR_NO_SELECTION'))
    return
  }

  const files = app.vault.getFiles().filter(isSheetFile).sort((a, b) => a.path.localeCompare(b.path))

  if (files.length === 0) {
    new Notice(t('CROSS_FILE_NO_FILES'))
    return
  }

  new SheetFilePicker(app, files, t('CROSS_FILE_PICK_FILE'), (file) => {
    void (async () => {
      try {
        const sourceWorkbook = await readWorkbook(app, file)

        if (!sourceWorkbook) {
          new Notice(t('CROSS_FILE_UNREADABLE').replace('{file}', file.path))
          return
        }

        const options = listCandidateColumns(file, sourceWorkbook)

        if (options.length === 0) {
          new Notice(t('CROSS_FILE_NO_COLUMNS').replace('{file}', file.path))
          return
        }

        new ColumnPicker(app, options, t('CROSS_FILE_PICK_COLUMN'), (option) => {
          void applyExternalList(api, option)
        }).open()
      }
      catch (error) {
        reportError(error)
      }
    })()
  }).open()
}

async function applyExternalList(api: FUniver, option: ColumnOption): Promise<void> {
  try {
    const workbook = api.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const activeRange = workbook?.getActiveRange()

    if (!workbook || !sheet || !activeRange) {
      throw new Error(t('CROSS_REF_ERR_NO_SELECTION'))
    }

    const rule = api.newDataValidation()
      .requireValueInList(option.values)
      .setAllowInvalid(false)
      .setAllowBlank(true)
      .setOptions({
        showErrorMessage: true,
        errorStyle: DataValidationErrorStyle.STOP,
        errorTitle: t('XREF_VALIDATION_TITLE'),
        error: t('CROSS_FILE_VALIDATION_ERROR').replace('{source}', `${option.file.basename} · ${option.sheetName}!${option.columnLetter}`),
      })
      .build()

    activeRange.setDataValidation(rule)

    new Notice(
      t('CROSS_FILE_RESULT')
        .replace('{count}', String(option.values.length))
        .replace('{source}', `${option.file.basename} · ${option.sheetName}!${option.columnLetter}`),
    )
  }
  catch (error) {
    reportError(error)
  }
}
