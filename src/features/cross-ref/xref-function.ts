import type { IAccessor } from '@univerjs/core'
import type { IFunctionInfo } from '@univerjs/engine-formula'
import { BaseFunction, FunctionType, IFunctionService, StringValueObject } from '@univerjs/engine-formula'
import { XREF_FUNCTION_NAME } from './xref'

/**
 * `XREF` is a marker function: it never computes anything meaningful, it just
 * makes `=XREF(Items!C)` a valid formula so the cell shows no error and the
 * name participates in the formula autocomplete. The reference argument itself
 * is autocompleted by Univer's formula editor, which is the whole point of
 * expressing the directive as a formula.
 */
class XrefFunction extends BaseFunction {
  override calculate(): StringValueObject {
    return new StringValueObject(XREF_FUNCTION_NAME)
  }
}

const XREF_DESCRIPTION: IFunctionInfo = {
  functionName: XREF_FUNCTION_NAME,
  functionType: FunctionType.Lookup,
  description: 'Marks this column as referencing another sheet column: XREF(Items!C)',
  abstract: 'Cross-sheet reference marker',
  functionParameter: [
    {
      name: 'reference',
      detail: 'Column to reference, e.g. Items!C',
      example: 'Items!C',
      require: 1,
      repeat: 0,
    },
  ],
}

let injectorRef: IAccessor | null = null
let registered = false

/**
 * The injector exists before any plugin starts, but `IFunctionService` is only
 * provided once `UniverFormulaEnginePlugin` has started, which happens when the
 * first workbook is created. Keep the injector around and register later.
 */
export function setXrefInjector(injector: IAccessor): void {
  injectorRef = injector
}

/**
 * Register the XREF marker function once the formula service exists.
 * Returns false while plugins are still starting; callers may retry later.
 */
export function ensureXrefFunction(): boolean {
  if (registered || !injectorRef) {
    return registered
  }

  try {
    const functionService = injectorRef.get(IFunctionService)

    if (!functionService) {
      return false
    }

    functionService.registerExecutors(new XrefFunction(XREF_FUNCTION_NAME))
    functionService.registerDescriptions(XREF_DESCRIPTION)
    registered = true
  }
  catch {
    // Service not provided yet; a later call retries.
    return false
  }

  return true
}
