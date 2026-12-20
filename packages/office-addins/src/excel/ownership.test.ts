import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

test('H07 guards native titles through adoption, reopen, undo and manual edits [cap:EXCEL-ADOPTCHART] [cap:EXCEL-APPLYCHARTEDIT] [cap:HOST-2206] [cap:HOST-2227]', async () => {
  const identity = { instance: 'book', sheet: 'tab', id: '42' }
  const expected = { ...identity, name: 'Chart 3', kind: 'Line', title: 'Revenue' }
  const writes: string[] = [], settings = new Map<string, string>()
  const title = { text: 'Revenue', visible: true, load() {}, set(data: { readonly text: string }) {
    title.text = data.text
    writes.push(data.text)
  } }
  const chart = { id: '42', chartType: 'Line', name: 'Chart 3', title, top: 100, height: 72, style: 3, load() {} }
  const charts = { load() {}, items: [chart], add() { throw new Error('Do not replace native charts') } }
  const worksheet = { id: 'tab', name: 'Sales', load() {}, charts }
  const range = {
    address: 'Sales!A1', worksheet, rowIndex: 0, columnIndex: 0, rowCount: 1, columnCount: 1,
    load() {}, getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values: [[1]], formulas: [[1]], text: [['1']], valueTypes: [['Double']], numberFormat: [['General']],
  }
  const workbook = {
    getSelectedRange: () => range,
    settings: {
      getItemOrNullObject: (key: string) => ({ isNullObject: !settings.has(key), value: settings.get(key), load() {}, delete() { settings.delete(key) } }),
      add(key: string, value: string) { settings.set(key, value) },
    },
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook, sync: async () => {} }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const current = { tenant: 'T', principal: 'user', revision: 4, instance: 'book', selection: '42', now: 1, editor: true, connected: true, permitted: true }
  const evidence = { ...identity, extensions: false, titleKind: 'plain' }
  const provider = { expires: 10, current: () => current, inspect: () => evidence }
  const open = async () => accepted(await openExcel(office, runtime))
  const pane = await open()
  expect(pane).toMatchObject({ chartChoices: ['excel.adoptChart', 'excel.applyChartEdit'] })
  const adopt = { operation: 'excel.adoptChart', request: 'first', expected }
  const grant = accepted(pane.approveChart(provider, adopt))
  expect(grant.discover()).toEqual(['excel.adoptChart'])
  const owned = { ...expected, schema: 1, revision: 1 }
  expect(await grant.invoke(adopt.operation, adopt.request)).toEqual({ chart: owned })
  expect(writes).toEqual([])
  expect(settings.size).toBe(1)
  const reopened = await open()
  const edit = { operation: 'excel.applyChartEdit', request: 'edit', expected: owned, title: 'Forecast' }
  const apply = async (input: unknown, request: string) => accepted(reopened.approveChart(provider, input)).invoke(edit.operation, request)
  evidence.extensions = true
  expect(await apply(edit, 'edit')).toMatchObject({ refused: 'unsupported' })
  evidence.extensions = false
  evidence.titleKind = 'formula'
  expect(await apply(edit, 'edit')).toMatchObject({ refused: 'unsupported' })
  evidence.titleKind = 'plain'
  chart.top = 141
  chart.style = 8
  const changed = { ...owned, title: 'Forecast', revision: 2 }
  const undo = { operation: edit.operation, expected: changed, title: 'Revenue' }
  expect(await apply(edit, 'edit')).toEqual({ chart: changed, inverse: undo })
  expect(chart).toMatchObject({ top: 141, height: 72, style: 8, title: { text: 'Forecast' } })
  expect(await apply(edit, 'edit')).toMatchObject({ refused: 'changed_since' })
  const restored = { ...owned, revision: 3 }
  expect(await apply({ ...undo, request: 'undo' }, 'undo')).toEqual({ chart: restored, inverse: { operation: edit.operation, expected: restored, title: 'Forecast' } })
  const redo = { ...edit, expected: restored, request: 'redo' }
  expect(await apply(redo, 'redo')).toMatchObject({ chart: { title: 'Forecast', revision: 4 } })
  title.text = 'Manual title'
  const latest = { ...undo, expected: { ...changed, revision: 4 }, request: 'later' }
  expect(await apply(latest, 'later')).toMatchObject({ refused: 'changed_since' })
  chart.id = 'different'
  expect(await apply(latest, 'later')).toMatchObject({ refused: 'changed_since' })
  charts.items.length = 0
  expect(await apply(latest, 'later')).toMatchObject({ refused: 'deleted' })
  expect(writes).toEqual(['Forecast', 'Revenue', 'Forecast'])
  expect(title.text).toBe('Manual title')
})
