import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function workbook() {
  const rows = [['Key', 'Value'], ['Local', 42]]
  const host = { reads: 0, writes: 0, sync: async () => {} }
  const range = {
    address: 'Sales!A1:B2', rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
    worksheet: { id: 'tab', name: 'Sales', load() {}, charts: { add(chartType: string) {
      host.writes++
      return { name: 'First', chartType, load() {} }
    } } },
    values: rows, formulas: rows, text: rows.map((row) => row.map(String)), valueTypes: [['String', 'String'], ['String', 'Double']],
    numberFormat: rows.map(() => ['General', 'General']), load() {},
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({
    workbook: { getSelectedRange() { host.reads++; return range } }, sync: host.sync,
  }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const provider = { expires: 5, current: () => ({ tenant: 'T', principal: 'owner', instance: 'book', selection: 'range', revision: 2, editor: true, now: 1, permitted: true, connected: true }) }
  const grant = { inspect: true, columns: [0, 1] }
  const session = async () => {
    const pane = accepted(await openExcel(office, runtime)), snapshot = accepted(await pane.read())
    return { pane, snapshot, lease: accepted(pane.approveRead(snapshot, provider, grant)) }
  }
  return { session, host, provider, grant }
}

test('P03 retires both Excel read operations when the same selection is reviewed again [cap:EXCEL-INSPECTSELECTION] [cap:EXCEL-PREVIEWPUBLISH]', async () => {
  const { session, host, provider, grant } = workbook()
  const { pane, lease } = await session(), independent = await session()
  const waiting = Promise.withResolvers<void>()
  host.sync = () => waiting.promise
  const inspect = lease.invoke('excel.inspectSelection'), preview = lease.invoke('excel.previewPublish')
  const reread = pane.read()
  const choices = lease.discover()
  waiting.resolve()
  const fresh = accepted(await reread)
  expect(choices).toEqual([])
  expect(await inspect).toMatchObject({ refused: 'host_unavailable' })
  expect(await preview).toMatchObject({ refused: 'host_unavailable' })
  expect(independent.lease.discover()).toEqual(['excel.inspectSelection', 'excel.previewPublish'])
  const renewed = accepted(pane.approveRead(fresh, provider, grant))
  expect(await renewed.invoke('excel.inspectSelection')).toEqual(fresh)
  host.sync = async () => { throw new Error('Host disconnected') }
  expect(isRefusal(await pane.read())).toBe(true)
  const reads = host.reads
  expect(renewed.discover()).toEqual([])
  expect(await renewed.invoke('excel.previewPublish')).toMatchObject({ refused: 'host_unavailable' })
  expect(host.reads).toBe(reads)
  expect(host.writes).toBe(0)
})

test('P03 consumes Excel preview access on insertion while preserving the edit receipt [cap:EXCEL-INSPECTSELECTION] [cap:EXCEL-PREVIEWPUBLISH]', async () => {
  const { session, host, provider } = workbook()
  const { pane, snapshot, lease } = await session()
  const request = { operation: 'excel.insertChart', request: 'one', type: 'Line' }
  const edit = accepted(pane.approveEdit(snapshot, provider, request))
  const run = () => edit.invoke(request.operation, request.request)
  const first = accepted(await run())
  expect(lease.discover()).toEqual([])
  expect(await lease.invoke('excel.previewPublish')).toMatchObject({ refused: 'host_unavailable' })
  expect(await run()).toEqual(first)
  expect(host.reads).toBe(2)
  expect(host.writes).toBe(1)
})
