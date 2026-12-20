import { isRefusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

test('H07 refuses adoption and title changes outside the approved chart selection [cap:EXCEL-ADOPTCHART] [cap:EXCEL-APPLYCHARTEDIT] [cap:HOST-2206] [cap:HOST-2227]', async () => {
  const runtime: ExcelRuntime = { run: async () => { throw new Error('Do not read unapproved charts') } }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const pane = await openExcel(office, runtime)
  if (isRefusal(pane)) throw new Error(pane.message)
  const expected = { instance: 'book', sheet: 'tab', id: '42', name: 'Chart 3', kind: 'Line', title: 'Sales' }
  const current = { tenant: 'T', principal: 'owner', revision: 4, instance: 'book', selection: '43', now: 1, editor: true, connected: true, permitted: true }
  const provider = { expires: 10, current: () => current, inspect: () => ({ instance: 'book', sheet: 'tab', id: '42', extensions: false, titleKind: 'plain' }) }
  const adopt = { operation: 'excel.adoptChart', request: 'first', expected }
  const edit = { operation: 'excel.applyChartEdit', request: 'second', expected: { ...expected, schema: 1, revision: 1 }, title: 'Forecast' }
  for (const command of [adopt, edit]) {
    expect(pane.approveChart(provider, command)).toMatchObject({ refused: 'not_allowed' })
  }
  current.selection = '42'
  const approved = pane.approveChart(provider, edit)
  if (isRefusal(approved)) throw new Error(approved.message)
  expect(approved.discover()).toEqual(['excel.applyChartEdit'])
  current.selection = '43'
  expect(await approved.invoke(edit.operation, edit.request)).toMatchObject({ refused: 'host_unavailable' })
  expect(approved.discover()).toEqual([])
})
