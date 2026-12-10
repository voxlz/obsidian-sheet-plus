import type { IDataValidationRule, Injector } from '@univerjs/core'
import { DataValidationType } from '@univerjs/core'
import { DataValidatorRegistryService } from '@univerjs/data-validation'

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

let injectorRef: Injector | null = null
let installed = false

/**
 * The sheet view only holds a facade, so the injector is captured where it is
 * created and used once the workbook reports `LifecycleStages.Steady`.
 */
export function setLabelInjector(injector: Injector): void {
  injectorRef = injector
}

/**
 * Teach the built-in list validator to name linked rules "Linked · <source>".
 * Purely a naming change: validation type, editing UI and stored data are
 * untouched, and a failure here only costs the nicer label.
 */
export function installLinkedRuleLabel(): void {
  if (installed || !injectorRef) {
    return
  }

  try {
    const registry = injectorRef.get(DataValidatorRegistryService)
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

    installed = true
  }
  catch (error) {
    console.error('[cross-ref] could not label linked rules', error)
  }
}
