import type { IDataValidationRule, Injector } from '@univerjs/core'
import { DataValidationType, LocaleService } from '@univerjs/core'
import type { IFormulaResult, IValidatorCellInfo } from '@univerjs/data-validation'
import { DataValidatorRegistryService } from '@univerjs/data-validation'
import { deserializeListOptions } from '@univerjs/sheets'
import { ListValidator } from '@univerjs/sheets-data-validation'
import { logInfo } from '../../utils/error-log'

/**
 * Validation type for "this value must be referenced by a linked dropdown".
 *
 * It reuses the list validator's rules engine but deliberately does **not** take
 * the dropdown widget: Univer draws that arrow for every list validator and
 * ignores `showDropDown`, so a distinct type is the only way to get a pure
 * validation with no arrow.
 */
export const REFERENCED_TYPE = 'crossRefUsed'

const REFERENCED_TITLE = 'Referenced'

class ReferencedValidator extends ListValidator {
  override id = REFERENCED_TYPE
  override title = REFERENCED_TITLE
  override order = 52

  override generateRuleName(): string {
    return REFERENCED_TITLE
  }

  override generateRuleErrorMessage(): string {
    return REFERENCED_TITLE
  }

  override async isValidType(
    cellInfo: IValidatorCellInfo,
    _formula: IFormulaResult,
    rule: IDataValidationRule,
  ): Promise<boolean> {
    // `cellInfo.value` comes from the cell's `v`, which formatted cells do not
    // have — their text lives in the document stream. Fall back through every
    // representation before deciding the cell is empty.
    const raw = cellInfo.worksheet?.getCellRaw(cellInfo.row, cellInfo.column)
    const text = cellText(cellInfo.value)
      ?? cellText((raw as { p?: { body?: { dataStream?: string } } } | null)?.p?.body?.dataStream)
      ?? cellText((raw as { v?: unknown } | null)?.v)
      ?? cellText(cellInfo.interceptValue)

    if (text === null) {
      return true
    }

    return deserializeListOptions(rule.formula1 ?? '').includes(text)
  }
}

/** Formatted cells carry their text in a document stream, not in `value`. */
function cellText(value: unknown): string | null {
  if (typeof value === 'string') {
    const trimmed = value.trim()
    return trimmed || null
  }

  if (typeof value === 'number' || typeof value === 'boolean') {
    return String(value)
  }

  const stream = (value as { body?: { dataStream?: string } } | null)?.body?.dataStream

  if (typeof stream === 'string') {
    const text = stream.replace(/[\r\n]+$/, '').trim()
    return text || null
  }

  return null
}

let registered = false

export function referencedRuleType(): string {
  return registered ? REFERENCED_TYPE : DataValidationType.LIST
}

/**
 * Register the type and lend it the list formula editor (so the validation
 * panel can still show it) but not the dropdown widget.
 */
export function registerReferencedValidator(injector: Injector): void {
  if (registered) {
    return
  }

  try {
    const registry = injector.get(DataValidatorRegistryService)

    if (!registry.getValidatorItem(REFERENCED_TYPE)) {
      registry.register(new ReferencedValidator(injector.get(LocaleService), injector))
    }

    const referenced = registry.getValidatorItem(REFERENCED_TYPE)
    const list = registry.getValidatorItem(DataValidationType.LIST)

    if (!referenced || !list) {
      return
    }

    referenced.formulaInput = list.formulaInput
    registered = true
    logInfo('referenced-validator', `registered ${REFERENCED_TYPE}`)
  }
  catch (error) {
    console.error('[cross-ref] could not register the referenced validation type', error)
    logInfo('referenced-validator', `registration failed: ${String(error)}`)
  }
}
