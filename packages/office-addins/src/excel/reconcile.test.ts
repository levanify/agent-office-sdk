import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function linked() {
  const source = { schema: 1, revision: 1, instance: 'book', sheet: 'tab', chart: 'sales', binding: 'first', key: 'Key', values: ['Total'] }
  const values: (number | string)[][] = [['Key', 'Total', 'Private'], ['Confidential', 12, 'Other'], ['Second', 9, 'Hidden']]
  const hidden = new Set<number>()
  const formats = values.map((row) => row.map(() => 'General'))
  const range = {
    address: 'Same!A1:C3', worksheet: { id: 'tab', name: 'Same', load() {} }, rowIndex: 0, columnIndex: 0,
    rowCount: 3, columnCount: 3, load() {}, getRow: (i: number) => ({ rowHidden: hidden.has(i), load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values, get formulas() { return [values[0], ['Confidential', '=6+6', 'Other'], values[2]] },
    get text() { return values.map((row) => row.map(String)) }, numberFormat: formats,
    valueTypes: [['String', 'String', 'String'], ['String', 'Double', 'String'], ['String', 'Double', 'String']],
  }
  const application = { calculationState: 'Done', calculationMode: 'Automatic', load() {} }
  const workbook = {
    getSelectedRange: () => range,
    settings: {
      getItemOrNullObject: (id: string) => ({ isNullObject: id !== 'AgentOffice.first', value: JSON.stringify(source), load() {}, delete() {} }),
      add() {},
    },
    bindings: {
      getItemOrNullObject: (id: string) => ({ isNullObject: id !== 'AgentOffice.first', type: 'Range', getRange: () => range, load() {}, delete() {} }),
      add() {},
    },
  }
  const current = { tenant: 'T', principal: 'reader', revision: 4, instance: 'book', selection: 'cells', now: 1, connected: true, permitted: true }
  const provider = { expires: 10, current: () => current }
  const host = { runs: 0, onSync() {} }
  const runtime: ExcelRuntime = { run: async (fn) => {
    host.runs++
    return fn({ workbook, application, sync: async () => host.onSync() })
  } }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readOnly' }, requirements: { isSetSupported: () => true },
  } }
  const open = async () => accepted(await openExcel(office, runtime))
  return { open, source, provider, application, host, current, values, formats, hidden }
}

test('L02 coalesces connected comparisons and detects missed role changes without disclosing data [cap:EXCEL-RECONCILE] [cap:HOST-2207] [cap:HOST-2218] [cap:HOST-2231] [cap:HOST-2232]', async () => {
  const f = linked(), pane = await f.open()
  expect(pane).toMatchObject({ canReconcile: true })
  const lease = accepted(pane.approveReconcile(f.provider, f.source))
  expect(lease.discover()).toEqual(['excel.reconcile'])
  const check = () => lease.invoke('excel.reconcile')
  const initial = { mode: 'manual', state: 'initial', sequence: 1, affected: ['sales'] }
  expect(await Promise.all([check(), check()])).toEqual([initial, initial])
  expect(f.host.runs).toBe(1)
  f.values[1] = ['Confidential', 12, 'Changed elsewhere']
  expect(await check()).toEqual({ mode: 'manual', state: 'unchanged', sequence: 1, affected: [] })
  f.application.calculationState = 'Pending'
  f.values[1] = ['Confidential', 13, 'Changed elsewhere']
  expect(await check()).toEqual({ mode: 'manual', state: 'stale', sequence: 1, affected: [] })
  f.application.calculationState = 'Done'
  expect(await check()).toEqual({ mode: 'manual', state: 'changed', sequence: 2, affected: ['sales'] })
  f.hidden.add(2)
  expect(await check()).toMatchObject({ state: 'changed', sequence: 3 })
  f.formats[1] = ['General', '0.00', 'General']
  expect(await check()).toMatchObject({ state: 'changed', sequence: 4 })
  f.application.calculationMode = 'Manual'
  expect(await check()).toMatchObject({ state: 'stale', sequence: 4 })
  f.application.calculationMode = 'Automatic'
  f.host.onSync = () => { f.current.connected = false }
  expect(await check()).toMatchObject({ refused: 'host_unavailable' })
  f.current.connected = true
  expect(lease.discover()).toEqual([])
  f.host.onSync = () => {}
  f.values[2] = ['Second', 900, 'Hidden']
  const renewed = accepted((await f.open()).approveReconcile(f.provider, f.source))
  expect(await renewed.invoke('excel.reconcile')).toEqual(initial)
  f.values[0] = ['Key', 'Renamed', 'Private']
  expect(await renewed.invoke('excel.reconcile')).toMatchObject({ refused: 'changed_since' })
  expect(JSON.stringify(renewed.activity())).not.toMatch(/Confidential|Hidden|Other|900/)
})
