import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

async function worksheet() {
  const cells = [['Region', 'Sales'], ['East', 5]]
  const state = { syncs: 0, insertions: 0, move() {} }
  const origin = { address: 'Sales!A1:B2', rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2 }
  const tab = { id: 'original', name: 'Sales' }
  const requested = new Set<string>()
  const load = (fields: string) => {
    for (const field of fields.split(',')) requested.add(field)
  }
  const range = {
    ...origin, load,
    worksheet: { ...tab, load, charts: { add(chartType: string) {
      state.insertions++
      return { name: 'Chart', chartType, load() {} }
    } } },
    values: cells, formulas: cells, get text() { return cells.map((row) => row.map(String)) },
    valueTypes: [['String', 'String'], ['String', 'Double']], numberFormat: cells.map(() => ['General', 'General']),
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const context = { workbook: { getSelectedRange: () => range }, sync: async () => {
    state.syncs++
    if (requested.has('values')) state.move()
    for (const [name, value] of Object.entries(origin)) if (requested.has(name)) Object.assign(range, { [name]: value })
    for (const [name, value] of Object.entries(tab)) if (requested.has(name)) Object.assign(range.worksheet, { [name]: value })
    requested.clear()
  } }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const runtime: ExcelRuntime = { run: async (perform) => perform(context) }
  const pane = accepted(await openExcel(office, runtime))
  return { pane, origin, tab, cells, state }
}

test('H03 refuses an address, dimension or sheet change while fetching values in the second batch [cap:XL01]', async () => {
  for (const edit of [
    { address: 'Sales!D1:E2' }, { rowIndex: 3 }, { columnIndex: 3 }, { rowCount: 3 }, { columnCount: 3 },
    { name: 'Renamed' }, { id: 'copy' },
  ]) {
    const f = await worksheet()
    f.state.move = () => {
      Object.assign('name' in edit || 'id' in edit ? f.tab : f.origin, edit)
      f.cells[1] = ['Other', 11]
    }
    const result = await f.pane.read()
    expect(result).toMatchObject({ refused: 'changed_since' })
    expect(JSON.stringify(result)).not.toContain('Other')
    expect(f.state.syncs).toBe(2)
  }
})

test('H01 blocks chart creation after an equal-sized range moves and accepts a new review [cap:XL01]', async () => {
  const f = await worksheet()
  const initial = accepted(await f.pane.read())
  f.state.move = () => { f.origin.address = 'Sales!D1:E2'; f.origin.columnIndex = 3 }
  expect(await f.pane.insert(initial)).toMatchObject({ refused: 'changed_since' })
  expect(f.state.insertions).toBe(0)
  const next = accepted(await f.pane.read())
  expect(next).toMatchObject({ address: 'Sales!D1:E2', column: 3 })
  expect(await f.pane.insert(next)).toMatchObject({ name: 'Chart' })
  expect(f.state.insertions).toBe(1)
})
