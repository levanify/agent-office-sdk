import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

test('L01 rejects replacement during Excel table value loading without an extra sync [cap:HOST-2217]', async () => {
  const state = { syncs: 0, id: 'first', next: 'second', loaded: false, writes: 0 }
  const values = [['Key', 'Value'], ['First', 1]]
  const range = {
    address: 'Sales!A1:B2', rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
    worksheet: { id: 'sheet', name: 'Sales', load() {}, charts: { add(chartType: string) {
      state.writes++
      return { name: 'New', chartType, load() {} }
    } } },
    values, formulas: values, text: [['Key', 'Value'], ['First', '1']], valueTypes: [['String', 'String'], ['String', 'Double']],
    numberFormat: [['General', 'General'], ['General', 'General']], load(fields: string) { state.loaded = fields.includes('values') },
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const collection = {
    load() {},
    get items() { return [{ id: state.id, name: 'Sales', showHeaders: true, showTotals: false, getRange: () => range }] },
  }
  const runtime: ExcelRuntime = { run: async (action) => action({
    workbook: { getSelectedRange: () => ({ ...range, getTables: () => collection }) },
    sync: async () => {
      state.syncs++
      if (state.loaded) state.id = state.next
      state.loaded = false
    },
  }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const pane = accepted(await openExcel(office, runtime))
  expect(await pane.readTable()).toMatchObject({ refused: 'changed_since' })
  expect(state.syncs).toBe(3)
  const fresh = accepted(await pane.readTable())
  expect(fresh.table?.id).toBe('second')
  state.next = 'third'
  expect(await pane.insert(fresh)).toMatchObject({ refused: 'changed_since' })
  expect(state.writes).toBe(0)
  state.id = ' third '
  expect(await pane.readTable()).toMatchObject({ refused: 'invalid' })
})
