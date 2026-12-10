import type { FUniver } from '@univerjs/core/facade'
import type { IRange } from '@univerjs/core'
import { DataValidationErrorStyle } from '@univerjs/core'
import { t } from '../../lang/helpers'
import { markLinkedRule } from './linked-label'
import { referencedRuleType } from './referenced-validator'

/**
 * Attach a validation rule that only accepts values the linked dropdowns
 * actually reference. Cells that fall outside that allow-list get the standard
 * validation error marker — no panel, no report.
 *
 * `showDropDown: false` keeps it validation-only, so the cells do not gain a
 * dropdown arrow.
 */
export function applyReferenceRule(
  api: FUniver,
  sheetId: string,
  range: IRange,
  allowedValues: string[],
): boolean {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getSheetBySheetId(sheetId)

  if (!workbook || !sheet) {
    return false
  }

  const rule = api.newDataValidation()
    .requireValueInList(allowedValues, false, false)
    .setAllowInvalid(false)
    .setAllowBlank(true)
    .setOptions({
      showErrorMessage: true,
      errorStyle: DataValidationErrorStyle.STOP,
      errorTitle: t('REF_RULE_TITLE'),
      error: t('REF_RULE_ERROR'),
    })
    .build()

  // A distinct type keeps the dropdown arrow away and labels the rule.
  rule.rule.type = referencedRuleType()
  markLinkedRule(rule.rule, t('REF_RULE_SOURCE'))

  const target = sheet.getRange(range)

  target.setDataValidation(null)
  target.setDataValidation(rule)

  return true
}

/** Remove the rule from a range (used when the watched check is removed). */
export function clearReferenceRule(api: FUniver, sheetId: string, range: IRange): void {
  api.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getRange(range).setDataValidation(null)
}

/** Same as applyReferenceRule but resolves the sheet by its name. */
export function applyReferenceRuleByName(
  api: FUniver,
  sheetName: string,
  range: IRange,
  allowedValues: string[],
): boolean {
  const sheet = api.getActiveWorkbook()?.getSheetByName(sheetName)

  if (!sheet) {
    return false
  }

  return applyReferenceRule(api, sheet.getSheetId(), range, allowedValues)
}
