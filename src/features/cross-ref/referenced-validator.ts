import type { ICellRenderContext, IDataValidationRule, Injector } from '@univerjs/core'
import { DataValidationType, LocaleService } from '@univerjs/core'
import type { IBaseDataValidationWidget, IFormulaResult, IValidatorCellInfo } from '@univerjs/data-validation'
import { DataValidatorRegistryService } from '@univerjs/data-validation'
import { deserializeListOptions } from '@univerjs/sheets'
import { ListValidator } from '@univerjs/sheets-data-validation'
import { logInfo } from '../../utils/error-log'
import { referenceCountFor } from './reference-counts'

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

const PILL_FONT = '600 10px -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif'
const PILL_HEIGHT = 14
const PILL_PADDING = 4
const PILL_MIN_CELL_WIDTH = 40

/**
 * Draws the reference count in the corner of a validated cell: a red `(0)` when
 * nothing uses the value, a green `(n)` otherwise.
 */
class ReferenceCountWidget implements IBaseDataValidationWidget {
  zIndex = 1
  private seen = new Map<string, { draw: boolean, miss: boolean }>()

  private state(unitId: string, sheetId: string): { draw: boolean, miss: boolean } {
    const key = `${unitId}|${sheetId}`
    let entry = this.seen.get(key)

    if (!entry) {
      entry = { draw: false, miss: false }
      this.seen.set(key, entry)
    }

    return entry
  }

  drawWith(ctx: CanvasRenderingContext2D, info: ICellRenderContext): void {
    const text = cellText(info.data?.v)
      ?? cellText((info.data as { p?: { body?: { dataStream?: string } } } | null)?.p?.body?.dataStream)

    if (text === null) {
      return
    }

    const state = this.state(info.unitId, info.subUnitId)

    if (!state.draw) {
      state.draw = true
      logInfo('reference-count-widget', `first draw sheet=${info.subUnitId} text="${text}"`)
    }

    const count = referenceCountFor(info.unitId, info.subUnitId, text)

    if (count === undefined) {
      if (!state.miss) {
        state.miss = true
        logInfo('reference-count-widget', `no count for "${text}" sheet=${info.subUnitId}`)
      }

      return
    }

    const bounds = info.primaryWithCoord
    const width = bounds.endX - bounds.startX
    const height = bounds.endY - bounds.startY

    if (width < PILL_MIN_CELL_WIDTH || height < PILL_HEIGHT + 2) {
      return
    }

    const label = `(${count})`
    ctx.save()
    ctx.font = PILL_FONT
    const labelWidth = ctx.measureText(label).width
    const pillWidth = labelWidth + PILL_PADDING * 2
    const x = bounds.endX - pillWidth - 3
    const y = bounds.startY + (height - PILL_HEIGHT) / 2

    ctx.beginPath()

    if (typeof ctx.roundRect === 'function') {
      ctx.roundRect(x, y, pillWidth, PILL_HEIGHT, PILL_HEIGHT / 2)
    }
    else {
      ctx.rect(x, y, pillWidth, PILL_HEIGHT)
    }

    ctx.fillStyle = count > 0 ? '#1e8e3e' : '#d93025'
    ctx.fill()
    ctx.fillStyle = '#fff'
    ctx.textBaseline = 'middle'
    ctx.fillText(label, x + PILL_PADDING, y + PILL_HEIGHT / 2)
    ctx.restore()
  }

  calcCellAutoHeight(): number | undefined {
    return undefined
  }

  calcCellAutoWidth(): number | undefined {
    return undefined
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
  try {
    const registry = injector.get(DataValidatorRegistryService)

    if (!registry.getValidatorItem(REFERENCED_TYPE)) {
      registry.register(new ReferencedValidator(injector.get(LocaleService), injector))
    }

    const referenced = registry.getValidatorItem(REFERENCED_TYPE)
    const list = registry.getValidatorItem(DataValidationType.LIST)

    if (!referenced) {
      return
    }

    // Univer builds one registry per sheet unit, so every registry needs its
    // own widget instance; without it the rule renders but draws no pill.
    const attached = !!referenced.canvasRender

    if (!attached) {
      referenced.canvasRender = new ReferenceCountWidget()
    }

    if (list) {
      referenced.formulaInput = list.formulaInput
    }

    registered = true
    logInfo(
      'referenced-validator',
      `registered ${REFERENCED_TYPE} widget=${attached ? 'already' : 'new'} list=${!!list}`,
    )
  }
  catch (error) {
    console.error('[cross-ref] could not register the referenced validation type', error)
    logInfo('referenced-validator', `registration failed: ${String(error)}`)
  }
}
