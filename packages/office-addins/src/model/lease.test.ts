import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, openPowerPoint, type ExcelRuntime, type PowerPointRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function scope(host: string) {
  const authority = { tenant: 'A', principal: 'reader', instance: 'file', revision: 2, selection: 'picked', connected: true, permitted: true, now: 1 }
  const provider = { current: () => authority, expires: 5 }
  const office = { onReady: async () => ({ host, platform: 'Mac' }), context: {
    document: { mode: 'readOnly' }, requirements: { isSetSupported: (set: string) => set === host + 'Api' },
  } }
  return { authority, provider, office }
}

async function excel() {
  const { authority, provider, office } = scope('Excel')
  const values = [['Item', 'Price', 'Other'], ['Book', 0, 95]]
  const range = {
    address: 'Sales!A1:C2', rowCount: 2, columnCount: 3, rowIndex: 0, columnIndex: 0,
    worksheet: { id: 'stable', name: 'Sales', load() {} }, load() {},
    values, text: values.map((row) => row.map(String)), formulas: values,
    valueTypes: [['String', 'String', 'String'], ['String', 'Integer', 'Double']],
    numberFormat: values.map((row) => row.map(() => 'General')),
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  let reads = 0
  const context = { workbook: { getSelectedRange() { reads++; return range } }, sync: async () => {} }
  const runtime: ExcelRuntime = { run: async (action) => action(context) }
  const pane = accepted(await openExcel(office, runtime)), selected = accepted(await pane.read())
  return { pane, selected, provider, authority, context, values, reads: () => reads }
}

test('U05 scopes Excel discovery and inspection to the approved revision [cap:EXCEL-INSPECTSELECTION]', async () => {
  const f = await excel()
  expect(f.pane).toMatchObject({ readChoices: ['excel.inspectSelection', 'excel.previewPublish'] })
  const lease = accepted(f.pane.approveRead(f.selected, f.provider, { inspect: true, columns: [] }))
  expect(lease.discover()).toEqual(['excel.inspectSelection'])
  expect(await lease.invoke('excel.inspectSelection')).toEqual(f.selected)
  f.authority.tenant = 'B'
  expect(lease.discover()).toEqual([])
  expect(await lease.invoke('excel.inspectSelection')).toMatchObject({ refused: 'host_unavailable' })
  expect(f.reads()).toBe(2)
  expect(JSON.stringify(lease.activity())).not.toContain('Book')
})

test('P03 discards the result of an Excel read revoked during sync [cap:EXCEL-INSPECTSELECTION]', async () => {
  const f = await excel()
  const lease = accepted(f.pane.approveRead(f.selected, f.provider, { inspect: true, columns: [] }))
  const waiting = Promise.withResolvers<void>()
  f.context.sync = () => waiting.promise
  const result = lease.invoke('excel.inspectSelection')
  lease.revoke()
  waiting.resolve()
  expect(await result).toMatchObject({ refused: 'host_unavailable' })
  expect(lease.discover()).toEqual([])
})

test('P04 keeps formula and unrelated fields out of a preview grant [cap:EXCEL-PREVIEWPUBLISH]', async () => {
  const f = await excel()
  expect(f.pane).toMatchObject({ readChoices: expect.arrayContaining(['excel.previewPublish']) })
  const columns = [0, 1]
  const lease = accepted(f.pane.approveRead(f.selected, f.provider, { inspect: false, columns }))
  columns.push(2)
  expect(lease.discover()).toEqual(['excel.previewPublish'])
  expect(await lease.invoke('excel.inspectSelection')).toMatchObject({ refused: 'not_allowed' })
  const result = await lease.invoke('excel.previewPublish')
  expect(result).toMatchObject({ headers: ['Item', 'Price'], rows: [[{ value: 'Book' }, { value: 0 }]] })
  expect(JSON.stringify(result)).not.toMatch(/Other|95|formula/)
  f.values[1] = ['Book', 3, 95]
  expect(await lease.invoke('excel.previewPublish')).toMatchObject({ refused: 'changed_since' })
  f.authority.now = 5
  expect(await lease.invoke('excel.previewPublish')).toMatchObject({ refused: 'host_unavailable' })
})

test('U05 inspects only the approved PowerPoint selection while connected [cap:POWERPOINT-INSPECT]', async () => {
  const { authority, provider, office } = scope('PowerPoint')
  const shape = { id: '19', type: 'GeometricShape', name: 'Net', fill: { setImage() {} }, load() {} }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [{ id: '256', setSelectedShapes() {} }] }),
    getSelectedShapes: () => ({ load() {}, items: [shape] }),
  }
  const runtime: PowerPointRuntime = { run: async (action) => action({ presentation, sync: async () => {} }) }
  const pane = accepted(await openPowerPoint(office, runtime)), selected = accepted(await pane.inspect())
  expect(pane).toMatchObject({ readChoices: ['powerpoint.inspect'] })
  const lease = accepted(pane.approveRead(selected, provider))
  expect(await lease.invoke('powerpoint.inspect')).toEqual(selected)
  shape.id = '20'
  expect(await lease.invoke('powerpoint.inspect')).toMatchObject({ refused: 'changed_since' })
  authority.connected = false
  expect(await lease.invoke('powerpoint.inspect')).toMatchObject({ refused: 'host_unavailable' })
})
