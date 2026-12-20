import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime, type GroupCommand } from '../public.ts'

function accepted<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}

test('L04 omits local role headings from a revert and never reads worksheet cells [cap:EXCEL-REVERT] [cap:HOST-2230]', async () => {
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const runtime: ExcelRuntime = { run: async () => { throw new Error('A revert must not read cells') } }
  const pane = accepted(await openExcel(office, runtime))
  const current = { tenant: 'tenant', principal: 'editor', instance: 'book', revision: 7, selection: 'binding', permitted: true, connected: true, editor: true, now: 2 }
  const sent: GroupCommand[] = []
  const provider = {
    current: () => current, expires: 10, allows: () => true,
    commit: async (command: GroupCommand) => {
      sent.push(command)
      return { tenant: 'tenant', group: 'group', deck: 'deck', request: 'undo', revision: 4, paused: true }
    },
  }
  const ids = { instance: 'book', sheet: 'sheet', chart: 'chart', binding: 'binding', revision: 1 }
  const source = { ...ids, schema: 1, key: 'Restricted category', values: ['Sensitive amount'] }
  const input = { operation: 'excel.revert', request: 'undo', previous: 'prior', revision: 3, tenant: 'tenant', group: 'group', deck: 'deck', source,
    targets: [{ slide: 'slide', object: 'shape', kind: 'chart' }] }
  const review = accepted(await pane.reviewGroup(provider, input))
  expect(review.preview).toEqual({ ...input, source: ids, sourceRevision: 7 })
  const grant = accepted(review.approve())
  expect(await grant.invoke(input.operation, input.request)).toMatchObject({ paused: true })
  expect(sent).toEqual([review.preview])
  expect(JSON.stringify(sent)).not.toMatch(/Restricted|Sensitive/)
})

function linked() {
  const source = { schema: 1, revision: 1, instance: 'book', sheet: 'tab', chart: 'sales', binding: 'first', key: 'Key', values: ['Total'] }
  const values: (number | string)[][] = [['Key', 'Total', 'Private'], ['Confidential', 12, 'Other'], ['Second', 9, 'Hidden']]
  const hidden = new Set<number>([2])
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
  const current = { tenant: 'T', principal: 'reader', revision: 4, instance: 'book', selection: 'first', editor: true, now: 1, connected: true, permitted: true }
  const provider = { expires: 10, current: () => current }
  const host = { runs: 0, onSync() {} }
  const runtime: ExcelRuntime = { run: async (fn) => {
    host.runs++
    return fn({ workbook, application, sync: async () => host.onSync() })
  } }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const open = async () => accepted(await openExcel(office, runtime))
  return { open, source, provider, application, host, current, values, formats, hidden }
}

test('L04 denies approval after losing a destination during publication review [cap:EXCEL-PUBLISH] [cap:EXCEL-REFRESH]', async () => {
  const f = linked(), pane = await f.open()
  const rights = { permitted: true }
  const provider = { ...f.provider, allows: () => rights.permitted, commit: async () => { throw new Error('No destination is authorized') } }
  const request = { tenant: 'T', deck: 'deck', group: 'report', request: 'first', source: f.source, targets: [{ slide: 'a', object: 'plot', kind: 'chart' }] }
  const publish = accepted(await pane.reviewGroup(provider, { ...request, operation: 'excel.publish', revision: 0 }))
  const refresh = accepted(await pane.reviewGroup(provider, { ...request, operation: 'excel.refresh', revision: 1 }))
  rights.permitted = false
  expect(publish.approve()).toMatchObject({ refused: 'not_allowed' })
  expect(refresh.approve()).toMatchObject({ refused: 'not_allowed' })
  rights.permitted = true
  expect(publish.approve()).toHaveProperty('refused')
  expect(refresh.approve()).toHaveProperty('refused')
})
