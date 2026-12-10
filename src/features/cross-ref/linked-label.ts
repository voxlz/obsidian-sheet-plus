import type { IDataValidationRule, Injector } from '@univerjs/core'
import { DataValidationType } from '@univerjs/core'
import { DataValidatorRegistryService } from '@univerjs/data-validation'
import { logInfo } from '../../utils/error-log'

/**
 * Rules produced for cross-file dropdowns stay ordinary list rules, so their
 * behaviour, editor and load semantics are untouched. They only carry a marker
 * recording the source, and the list validator is taught to show that marker in
 * the data-validation management panel instead of the generic rule name.
 */
const LINKED_MARKER = 'linkedSource'

const LINKED_LABEL = 'Linked'

interface MarkedRuleOptions {
  [LINKED_MARKER]?: string
}

export function markLinkedRule(rule: IDataValidationRule, sourceLabel: string): void {
  const options = (rule.bizInfo ?? {}) as MarkedRuleOptions
  options[LINKED_MARKER] = sourceLabel
  rule.bizInfo = options as IDataValidationRule['bizInfo']
}

export function linkedSourceOf(rule: IDataValidationRule | null | undefined): string | undefined {
  return ((rule?.bizInfo ?? {}) as MarkedRuleOptions)[LINKED_MARKER]
}

// Each sheet view has its own Univer instance and therefore its own validator
// registry, so the patch has to be applied once per injector.
const installed = new WeakSet<Injector>()

/**
 * Teach the built-in list validator to name linked rules "Linked · <source>".
 * Purely a naming change: validation type, editing UI and stored data are
 * untouched, and a failure here only costs the nicer label.
 */
export function installLinkedRuleLabel(injector: Injector): void {
  if (installed.has(injector)) {
    return
  }

  try {
    const registry = injector.get(DataValidatorRegistryService)
    const list = registry.getValidatorItem(DataValidationType.LIST)

    if (!list) {
      return
    }

    const original = list.generateRuleName.bind(list)

    list.generateRuleName = (rule: IDataValidationRule) => {
      const source = linkedSourceOf(rule)

      if (!source) {
        return original(rule)
      }

      return `${LINKED_LABEL} · ${source}`
    }

    installed.add(injector)
    logInfo('linked-label', 'list validator patched')
  }
  catch (error) {
    console.error('[cross-ref] could not label linked rules', error)
  }
}
