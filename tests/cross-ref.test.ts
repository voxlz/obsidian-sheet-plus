import { describe, expect, it, vi } from 'vitest'
import {
  buildRangeHyperLinkPayload,
  collectIdCells,
  findUnreferencedIds,
  linkSelectedIdsToDeclarations,
  normalizeId,
} from '../src/features/cross-ref/cross-ref'
import { resolveRangeRef } from '../src/features/cross-ref/range-ref'
import { parseXrefFormula } from '../src/features/cross-ref/xref'
import { columnLetter, listCandidateColumns } from '../src/features/cross-ref/external-source'

vi.mock('obsidian', () => ({
  moment: { locale: () => 'en' },
}))

type Grid = Array<Array<string | number | null>>

interface FakeSheetOptions {
  name: string
  id: string
  grid: Grid
}

function fakeSheet({ name, id, grid }: FakeSheetOptions) {
  return {
    getSheetName: () => name,
    getSheetId: () => id,
    getRange: (row: number, column: number, numRows: number, numColumns: number) => ({
      getValues: () => {
        const values: Grid = []
        for (let offset = 0; offset < numRows; offset++) {
          values.push(grid[row + offset]?.slice(column, column + numColumns) ?? [])
        }
        return values
      },
    }),
  }
}

function fakeWorkbook(sheets: ReturnType<typeof fakeSheet>[], activeIndex = 0) {
  const workbook = {
    getId: () => 'unit-1',
    getSheets: () => sheets,
    getSheetByName: (name: string) => sheets.find(sheet => sheet.getSheetName() === name) ?? null,
    getSheetBySheetId: (id: string) => sheets.find(sheet => sheet.getSheetId() === id) ?? null,
    getActiveSheet: () => sheets[activeIndex],
    getActiveRange: () => ({ getRange: () => ({ startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }) }),
    setActiveSheet: vi.fn(),
  }
  return workbook
}

function fakeApi(workbook: ReturnType<typeof fakeWorkbook>) {
  const executeCommand = vi.fn().mockResolvedValue(true)
  return {
    api: { getActiveWorkbook: () => workbook, executeCommand } as never,
    executeCommand,
  }
}

describe('normalizeId', () => {
  it('trims and lowercases for spreadsheet-style comparison', () => {
    expect(normalizeId('  P-001 ')).toBe('p-001')
  })
})

describe('collectIdCells', () => {
  it('skips blanks and reports absolute coordinates', () => {
    const sheet = fakeSheet({
      name: 'Projects',
      id: 's1',
      grid: [['P-001'], [null], ['  '], ['P-002']],
    })

    const cells = collectIdCells(sheet as never, { startRow: 0, endRow: 3, startColumn: 0, endColumn: 0 })

    expect(cells).toEqual([
      { value: 'P-001', row: 0, column: 0 },
      { value: 'P-002', row: 3, column: 0 },
    ])
  })

  it('keeps numeric IDs as strings', () => {
    const sheet = fakeSheet({ name: 'S', id: 's1', grid: [[1001]] })

    expect(collectIdCells(sheet as never, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }))
      .toEqual([{ value: '1001', row: 0, column: 0 }])
  })
})

describe('buildRangeHyperLinkPayload', () => {
  it('builds a sheet-and-range payload Univer can navigate', () => {
    expect(buildRangeHyperLinkPayload('s1', 1, 0)).toBe('#gid=s1&range=A2')
  })
})

describe('resolveRangeRef', () => {
  const sheet = fakeSheet({ name: 'Projects', id: 's1', grid: [['P-001']] })
  const workbook = fakeWorkbook([sheet])

  it('resolves a sheet-qualified A1 reference', () => {
    const resolved = resolveRangeRef(workbook as never, 'Projects!A2:A100')

    expect(resolved.sheet.getSheetName()).toBe('Projects')
    expect(resolved.range).toMatchObject({ startRow: 1, endRow: 99, startColumn: 0, endColumn: 0 })
  })

  it('requires a sheet name unless the active sheet is allowed', () => {
    expect(() => resolveRangeRef(workbook as never, 'A2:A100')).toThrow()
    expect(resolveRangeRef(workbook as never, 'A2:A100', true).sheet.getSheetName()).toBe('Projects')
  })

  it('reports unknown sheets by name', () => {
    expect(() => resolveRangeRef(workbook as never, 'Nope!A1:A2')).toThrow(/Nope/)
  })
})

describe('findUnreferencedIds', () => {
  const projects = fakeSheet({
    name: 'Projects',
    id: 's1',
    grid: [['P-001'], ['P-002'], ['p-003'], ['P-001']],
  })
  const tasks = fakeSheet({
    name: 'Tasks',
    id: 's2',
    grid: [['P-001'], ['P-003']],
  })

  it('reports declarations that are never referenced', () => {
    const { api } = fakeApi(fakeWorkbook([projects, tasks]))
    const report = findUnreferencedIds(api as never, 'Projects!A1:A4', 'Tasks!A1:A3')

    expect(report.totalDeclared).toBe(4)
    expect(report.totalDistinct).toBe(3)
    expect(report.referenced).toBe(2)
    expect(report.unreferenced).toEqual([{ value: 'P-002', row: 1, column: 0 }])
    expect(report.duplicates).toEqual([{ value: 'P-001', row: 3, column: 0 }])
  })

  it('matches IDs case-insensitively', () => {
    const { api } = fakeApi(fakeWorkbook([projects, tasks]))
    const report = findUnreferencedIds(api as never, 'Projects!A3:A3', 'Tasks!A2:A2')

    expect(report.unreferenced).toEqual([])
  })
})

describe('linkSelectedIdsToDeclarations', () => {
  it('links matched IDs to the declaring cell and counts the rest', async () => {
    const projects = fakeSheet({ name: 'Projects', id: 's1', grid: [['P-001'], ['P-002']] })
    const tasks = fakeSheet({ name: 'Tasks', id: 's2', grid: [['P-002'], ['P-999']] })
    const workbook = fakeWorkbook([tasks, projects])
    const { api, executeCommand } = fakeApi(workbook)

    const result = await linkSelectedIdsToDeclarations(api as never, 'Projects!A1:A2')

    expect(result).toEqual({ linked: 1, unmatched: 1, failed: 0 })
    expect(executeCommand).toHaveBeenCalledTimes(1)

    const [commandId, params] = executeCommand.mock.calls[0] as [string, any]
    expect(commandId).toBe('sheets.command.add-hyper-link')
    expect(params.unitId).toBe('unit-1')
    expect(params.subUnitId).toBe('s2')
    expect(params.link).toMatchObject({ row: 0, column: 0, payload: '#gid=s1&range=A2' })
    expect(typeof params.link.id).toBe('string')
  })
})

describe('parseXrefFormula', () => {
  it('parses a column reference marker', () => {
    expect(parseXrefFormula('=XREF(Items!C)')).toMatchObject({ sheetName: 'Items', column: 2 })
  })

  it('accepts lowercase and quoted sheet names', () => {
    expect(parseXrefFormula("=xref('My Sheet'!C:C)")).toMatchObject({ sheetName: 'My Sheet', column: 2 })
  })

  it('ignores ordinary formulas', () => {
    expect(parseXrefFormula('=SUM(A1:A2)')).toBeNull()
    expect(parseXrefFormula('')).toBeNull()
  })

  it('rejects a multi-column reference', () => {
    expect(parseXrefFormula('=XREF(Items!C:D)')).toBeNull()
  })
})

describe('columnLetter', () => {
  it('maps indexes to spreadsheet letters', () => {
    expect(columnLetter(0)).toBe('A')
    expect(columnLetter(25)).toBe('Z')
    expect(columnLetter(26)).toBe('AA')
  })
})

describe('listCandidateColumns', () => {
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

  it('returns one entry per usable column, excluding the header row', () => {
    const options = listCandidateColumns(file, workbook)

    expect(options.map(o => o.columnLetter)).toEqual(['A', 'B'])
    expect(options[0]).toMatchObject({ sheetName: 'Items', column: 0, header: 'ItemID' })
    expect(options[0].values).toEqual(['Sword', 'Shield', 'Rope'])
    expect(options[1].values).toEqual(['10', '20'])
  })
})
