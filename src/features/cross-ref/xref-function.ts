import type { IFunctionInfo } from '@univerjs/engine-formula'
import type { Injector } from '@univerjs/core'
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

/** Register the XREF marker function so the directive is a valid formula. */
export function registerXrefFunction(injector: Injector): void {
  const functionService = injector.get(IFunctionService)

  functionService.registerExecutors(new XrefFunction(XREF_FUNCTION_NAME))
  functionService.registerDescriptions(XREF_DESCRIPTION)
}
