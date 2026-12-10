import { describe, expect, it, vi } from 'vitest'
import {
  columnLetter,
  columnValues,
  findSheetByName,
  listCandidateColumns,
  sheetNames,
} from '../src/features/cross-ref/external-source'
import { refreshBindings, removeBinding, upsertBinding } from '../src/features/cross-ref/bindings'
import { findUnreferenced } from '../src/features/cross-ref/reference-check'
import { evaluateUsageCheck, sameCheck, specLabel } from '../src/features/cross-ref/usage-check'
import { checkSelectionAgainstLinks } from '../src/features/cross-ref/linked-usage'
import { TFile } from 'obsidian'
import type { CrossFileBinding } from '../src/features/cross-ref/bindings'

vi.mock('obsidian', () => ({
  moment: { locale: () => 'en' },
  TFile: class TFile {},
}))

const workbook = {
  id: 'wb',
  sheetOrder: ['items', 'empty'],
  sheets: {
    items: {
      id: 'items',
      name: 'Items',
      rowCount: 10,
      columnCount: 5,
      cellData: {
        0: { 0: { v: 'ItemID' }, 1: { v: 'Cost' } },
        1: { 0: { v: 'Sword' }, 1: { v: 10 } },
        2: { 0: { v: 'Shield' }, 1: { v: 20 } },
        3: { 0: { v: '  ' } },
        4: { 0: { v: 'Rope' } },
      },
    },
    empty: { id: 'empty', name: 'Empty', rowCount: 5, columnCount: 5, cellData: {} },
  },
} as never

const file = { path: 'Items.sheet', basename: 'Items', name: 'Items.sheet', extension: 'sheet' } as never

describe('columnLetter', () => {
  it('maps indexes to spreadsheet letters', () => {
    expect(columnLetter(0)).toBe('A')
    expect(columnLetter(25)).toBe('Z')
    expect(columnLetter(26)).toBe('AA')
  })
})

describe('findSheetByName', () => {
  it('finds a sheet and reports misses', () => {
    expect(findSheetByName(workbook, 'Items')?.name).toBe('Items')
    expect(findSheetByName(workbook, 'Nope')).toBeNull()
  })
})

describe('columnValues', () => {
  it('skips the header row and blank cells', () => {
    const sheet = findSheetByName(workbook, 'Items')!
    expect(columnValues(sheet, 0)).toEqual(['Sword', 'Shield', 'Rope'])
  })

  it('can include the header row', () => {
    const sheet = findSheetByName(workbook, 'Items')!
    expect(columnValues(sheet, 0, false)).toEqual(['ItemID', 'Sword', 'Shield', 'Rope'])
  })

  it('stringifies numeric values', () => {
    const sheet = findSheetByName(workbook, 'Items')!
    expect(columnValues(sheet, 1)).toEqual(['10', '20'])
  })
})

describe('listCandidateColumns', () => {
  it('offers sheet names first, then one entry per usable column', () => {
    const options = listCandidateColumns(file, workbook)

    expect(options[0]).toMatchObject({ kind: 'sheetNames', values: ['Items', 'Empty'] })
    expect(options.slice(1).map(option => option.columnLetter)).toEqual(['A', 'B'])
    expect(options[1]).toMatchObject({ sheetName: 'Items', column: 0, header: 'ItemID' })
    expect(options[1].values).toEqual(['Sword', 'Shield', 'Rope'])
  })
})

describe('sheetNames', () => {
  it('lists visible sheet names in order and skips hidden ones', () => {
    const book = {
      sheetOrder: ['a', 'b', 'c'],
      sheets: {
        a: { id: 'a', name: 'Alpha', cellData: {} },
        b: { id: 'b', name: 'Hidden', cellData: {}, hidden: 1 },
        c: { id: 'c', name: 'Gamma', cellData: {} },
      },
    } as never

    expect(sheetNames(book)).toEqual(['Alpha', 'Gamma'])
  })
})

describe('upsertBinding', () => {
  const base: CrossFileBinding = {
    targetPath: 'Target.sheet',
    sheetId: 's1',
    range: { startRow: 1, endRow: 3, startColumn: 1, endColumn: 1 },
    sourcePath: 'Items.sheet',
    sourceSheet: 'Items',
    sourceColumn: 0,
  }

  it('replaces a binding for the same target range', () => {
    const next = { ...base, sourceColumn: 2 }
    const result = upsertBinding([base], next)

    expect(result).toHaveLength(1)
    expect(result[0].sourceColumn).toBe(2)
  })

  it('keeps bindings for other ranges', () => {
    const other = { ...base, range: { startRow: 5, endRow: 5, startColumn: 1, endColumn: 1 } }
    const result = upsertBinding([base, other], { ...base, sourceColumn: 2 })

    expect(result).toHaveLength(2)
    expect(result.filter(binding => binding.sourceColumn === 2)).toHaveLength(1)
  })
})

describe('refreshBindings', () => {
  const sourceMarkdown = [
    '---', '', 'excel-pro-plugin: parsed', '', '---', '',
    '```sheet',
    JSON.stringify({
      id: 'src',
      sheetOrder: ['items'],
      sheets: {
        items: {
          id: 'items', name: 'Items', rowCount: 10, columnCount: 5,
          cellData: { 0: { 0: { v: 'ItemID' } }, 1: { 0: { v: 'Sword' } }, 2: { 0: { v: 'Shield' } } },
        },
      },
    }),
    '```',
  ].join('\n')

  function makeHarness(currentFormula?: string, criteriaType = 'list') {
    const setDataValidation = vi.fn()
    const range = {
      getDataValidation: () => (currentFormula === undefined
        ? null
        : {
            rule: { bizInfo: { linkedSource: 'Items.sheet · Items!A' } },
            getCriteriaType: () => criteriaType,
            getCriteriaValues: () => [undefined, currentFormula, undefined],
          }),
      setDataValidation,
    }
    const sheet = {
      getSheetId: () => 'target-sheet',
      getRange: () => range,
    }
    const api = {
      getActiveWorkbook: () => ({ getSheetBySheetId: () => sheet }),
      newDataValidation: () => {
        const builder: any = {
          requireValueInList: () => builder,
          setAllowInvalid: () => builder,
          setAllowBlank: () => builder,
          setOptions: () => builder,
          build: () => ({ rule: { formula1: JSON.stringify(['Sword', 'Shield']) } }),
        }
        return builder
      },
    }
    const app = {
      vault: {
        read: async () => sourceMarkdown,
        getAbstractFileByPath: () => Object.assign(new TFile(), { path: 'Items.sheet' }),
      },
    }
    return { api, app, setDataValidation }
  }

  const binding: CrossFileBinding = {
    targetPath: 'Target.sheet',
    sheetId: 'target-sheet',
    range: { startRow: 1, endRow: 3, startColumn: 1, endColumn: 1 },
    sourcePath: 'Items.sheet',
    sourceSheet: 'Items',
    sourceColumn: 0,
  }

  it('applies fresh values, clearing the previous rule first', async () => {
    const { api, app, setDataValidation } = makeHarness()
    const summary = await refreshBindings(app as never, api as never, 'Target.sheet', [binding])

    expect(summary).toEqual({ updated: 1, unchanged: 0, skipped: 0 })
    expect(setDataValidation).toHaveBeenCalledTimes(2)
    expect(setDataValidation).toHaveBeenNthCalledWith(1, null)
  })

  it('re-applies when a single-select rule should be multi-select', async () => {
    const { api, app, setDataValidation } = makeHarness(JSON.stringify(['Sword', 'Shield']), 'list')
    const summary = await refreshBindings(app as never, api as never, 'Target.sheet', [{ ...binding, multiple: true }])

    expect(summary).toEqual({ updated: 1, unchanged: 0, skipped: 0 })
    expect(setDataValidation).toHaveBeenCalledTimes(2)
  })

  it('leaves an identical multi-select rule untouched', async () => {
    const { api, app, setDataValidation } = makeHarness(JSON.stringify(['Sword', 'Shield']), 'listMultiple')
    const summary = await refreshBindings(app as never, api as never, 'Target.sheet', [{ ...binding, multiple: true }])

    expect(summary).toEqual({ updated: 0, unchanged: 1, skipped: 0 })
    expect(setDataValidation).not.toHaveBeenCalled()
  })

  it('leaves an identical rule untouched', async () => {
    const { api, app, setDataValidation } = makeHarness(JSON.stringify(['Sword', 'Shield']))
    const summary = await refreshBindings(app as never, api as never, 'Target.sheet', [binding])

    expect(summary).toEqual({ updated: 0, unchanged: 1, skipped: 0 })
    expect(setDataValidation).not.toHaveBeenCalled()
  })

  it('skips bindings whose source cannot be read', async () => {
    const { api, setDataValidation } = makeHarness()
    const app = {
      vault: {
        read: async () => '',
        getAbstractFileByPath: () => Object.assign(new TFile(), { path: 'Items.sheet' }),
      },
    }
    const summary = await refreshBindings(app as never, api as never, 'Target.sheet', [binding])

    expect(summary).toEqual({ updated: 0, unchanged: 0, skipped: 1 })
    expect(setDataValidation).not.toHaveBeenCalled()
  })

  it('ignores bindings for other target files', async () => {
    const { api, app, setDataValidation } = makeHarness()
    const summary = await refreshBindings(app as never, api as never, 'Other.sheet', [binding])

    expect(summary).toEqual({ updated: 0, unchanged: 0, skipped: 0 })
    expect(setDataValidation).not.toHaveBeenCalled()
  })
})

describe('columnValues with formatted cells', () => {
  it('reads rich-text cells that have no plain value', () => {
    const sheet = {
      cellData: {
        0: { 0: { v: 'ItemID' } },
        1: { 0: { p: { body: { dataStream: 'blue_crystal_ferronnière\r\n' } } } },
        2: { 0: { v: 'Plain' } },
      },
    } as never

    expect(columnValues(sheet, 0)).toEqual(['blue_crystal_ferronnière', 'Plain'])
  })

  it('prefers the plain value when both are present', () => {
    const sheet = {
      cellData: {
        0: { 0: { v: 'Header' } },
        1: { 0: { v: 'Plain', p: { body: { dataStream: 'Ignored\r\n' } } } },
      },
    } as never

    expect(columnValues(sheet, 0)).toEqual(['Plain'])
  })
})

describe('removeBinding', () => {
  const base: CrossFileBinding = {
    targetPath: 'Target.sheet',
    sheetId: 's1',
    range: { startRow: 1, endRow: 3, startColumn: 1, endColumn: 1 },
    sourcePath: 'Items.sheet',
    sourceSheet: 'Items',
    sourceColumn: 0,
  }

  it('removes only the matching target range', () => {
    const other = { ...base, range: { startRow: 9, endRow: 9, startColumn: 1, endColumn: 1 } }
    const result = removeBinding([base, other], base)

    expect(result).toHaveLength(1)
    expect(result[0].range.startRow).toBe(9)
  })
})

describe('findUnreferenced', () => {
  it('reports declared values that never appear in the referencing list', () => {
    const result = findUnreferenced(['Sword', 'Shield', 'Rope'], ['sword', 'SHIELD', 'shield'])

    expect(result.totalDeclared).toBe(3)
    expect(result.distinct).toBe(3)
    expect(result.referenced).toBe(2)
    expect(result.unreferenced).toEqual(['Rope'])
  })

  it('de-duplicates case-insensitively and reports repeats', () => {
    const result = findUnreferenced(['Sword', 'sword', 'Rope'], [])

    expect(result.distinct).toBe(2)
    expect(result.duplicates).toEqual(['sword'])
    expect(result.unreferenced).toEqual(['Sword', 'Rope'])
  })

  it('ignores blank entries', () => {
    const result = findUnreferenced(['Sword', '  ', ''], ['sword'])

    expect(result.totalDeclared).toBe(1)
    expect(result.unreferenced).toEqual([])
  })
})

describe('usage checks', () => {
  const declared = { filePath: 'A/Items.sheet', kind: 'column' as const, sheetName: 'Items', column: 0 }
  const referenced = { filePath: 'A/Entities.sheet', kind: 'column' as const, sheetName: 'Sheet1', column: 1 }

  it('treats the same pair as equal and different pairs as distinct', () => {
    const a = { id: '1', declared, referenced }
    const b = { id: '2', declared: { ...declared }, referenced: { ...referenced } }
    const c = { id: '3', declared: { ...declared, column: 5 }, referenced }

    expect(sameCheck(a, b)).toBe(true)
    expect(sameCheck(a, c)).toBe(false)
  })

  it('labels a column source readably', () => {
    expect(specLabel(declared)).toBe('Items.sheet · Items!A')
  })

  it('labels a sheet-name source readably', () => {
    expect(specLabel({ ...declared, kind: 'sheetNames' })).toBe('Items.sheet · sheet names')
  })
})

describe('checkSelectionAgainstLinks', () => {
  const targetMarkdown = [
    '---', '', 'excel-pro-plugin: parsed', '', '---', '',
    '```sheet',
    JSON.stringify({
      id: 'entities',
      sheetOrder: ['entities'],
      sheets: {
        entities: {
          id: 'entities', name: 'Entities', rowCount: 20, columnCount: 8,
          cellData: {
            1: { 1: { v: 'Sword' } },
            2: { 1: { v: 'Rope' } },
            3: { 1: { v: '' } },
          },
        },
      },
    }),
    '```',
  ].join('\n')

  const app = {
    vault: {
      read: async () => targetMarkdown,
      getAbstractFileByPath: () => Object.assign(new TFile(), { path: 'Entities.sheet' }),
    },
  }

  const binding = {
    targetPath: 'Entities.sheet',
    sheetId: 'entities',
    range: { startRow: 1, endRow: 3, startColumn: 1, endColumn: 1 },
    sourcePath: 'Items.sheet',
    sourceSheet: 'Items',
    sourceColumn: 0,
  }

  it('counts a value as used when a linked cell holds it', async () => {
    const report = await checkSelectionAgainstLinks(
      app as never, 'Items.sheet', 'Items', [0], ['Sword', 'Shield', 'Rope'], [binding] as never,
    )

    expect(report.noLinks).toBe(false)
    expect(report.unreferenced).toEqual(['Shield'])
    expect(report.referenced).toBe(2)
    expect(report.targets).toHaveLength(1)
  })

  it('reports when no link reads from the selected column', async () => {
    const report = await checkSelectionAgainstLinks(
      app as never, 'Items.sheet', 'Items', [3], ['Anything'], [binding] as never,
    )

    expect(report.noLinks).toBe(true)
  })
})

describe('evaluateUsageCheck (linked mode)', () => {
  const fileFor = (id: string, sheet: string, rows: Array<[number, string]>) => [
    '---', '', 'excel-pro-plugin: parsed', '', '---', '', '```sheet',
    JSON.stringify({
      id,
      sheetOrder: [id],
      sheets: {
        [id]: {
          id, name: sheet, rowCount: 20, columnCount: 6,
          cellData: Object.fromEntries(rows.map(([row, value]) => [row, { 0: { v: value } }])),
        },
      },
    }),
    '```',
  ].join('\n')

  const files: Record<string, string> = {
    'Items.sheet': fileFor('items', 'Items', [[0, 'ItemID'], [1, 'Sword'], [2, 'Shield'], [3, 'Rope']]),
    'Entities.sheet': fileFor('entities', 'Entities', [[1, 'Sword'], [2, 'Rope']]),
  }

  const app = {
    vault: {
      read: async (file: { path: string }) => files[file.path] ?? '',
      getAbstractFileByPath: (path: string) => (files[path]
        ? Object.assign(new TFile(), { path })
        : null),
    },
  }

  const binding = {
    targetPath: 'Entities.sheet',
    sheetId: 'entities',
    range: { startRow: 1, endRow: 2, startColumn: 0, endColumn: 0 },
    sourcePath: 'Items.sheet',
    sourceSheet: 'Items',
    sourceColumn: 0,
  }

  const check = {
    id: 'c1',
    mode: 'linked' as const,
    declared: { filePath: 'Items.sheet', kind: 'column' as const, sheetName: 'Items', column: 0 },
    range: { startRow: 1, endRow: 3, startColumn: 0, endColumn: 0 },
  }

  it('checks the stored selection against the linked ranges', async () => {
    const outcome = await evaluateUsageCheck(app as never, check as never, [binding] as never)

    expect(outcome.missing).toBe(false)
    expect(outcome.result?.unreferenced).toEqual(['Shield'])
  })

  it('marks the rule missing when nothing links to it', async () => {
    const outcome = await evaluateUsageCheck(app as never, check as never, [] as never)

    expect(outcome.missing).toBe(true)
  })
})
