import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, openPowerPoint, type ExcelRuntime, type PowerPointRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function grant(host: string) {
  const current = { tenant: 'tenant', principal: 'owner', instance: 'file', revision: 5, selection: 'region', permitted: true, connected: true, editor: true, now: 2 }
  const provider = { current: () => current, expires: 3 }
  const office = { onReady: async () => ({ host, platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: (name: string) => name === host + 'Api' },
  } }
  return { provider, current, office }
}
async function excel() {
  const access = grant('Excel'), writes: string[] = [], data = [['Item', 'Revenue'], ['Books', 42]]
  const range = {
    address: 'Sales!A1:B2', rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
    worksheet: { id: 'tab', name: 'Sales', load() {}, charts: { add(chartType: string) {
      writes.push(chartType)
      return { name: 'Local', chartType, load() {} }
    } } },
    values: data, formulas: data, text: [['Item', 'Revenue'], ['Books', '42']], valueTypes: [['String', 'String'], ['String', 'Double']],
    numberFormat: [['General', 'General'], ['General', 'General']], load() {},
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const stored = new Map<string, string>(), links = new Set<string>()
  const workbook = {
    getSelectedRange: () => range,
    bindings: {
      getItemOrNullObject: (id: string) => ({ isNullObject: !links.has(id), type: 'Range', load() {}, getRange: () => range, delete() { links.delete(id) } }),
      add(_source: unknown, _type: string, id: string) { links.add(id); writes.push('bind') },
    },
    settings: {
      getItemOrNullObject: (key: string) => ({ isNullObject: !stored.has(key), value: stored.get(key), load() {}, delete() { stored.delete(key) } }),
      add(key: string, value: string) { stored.set(key, value) },
    },
  }
  const context = { workbook, sync: async () => {} }
  const runtime: ExcelRuntime = { run: async (fn) => fn(context) }
  const pane = accepted(await openExcel(access.office, runtime)), selection = accepted(await pane.read())
  return { ...access, pane, selection, writes, context, links }
}

test('H01 deduplicates the approved Excel insertion and rejects permission loss before write [cap:EXCEL-INSERTCHART]', async () => {
  const f = await excel()
  expect(f.pane.editChoices).toEqual(expect.arrayContaining(['excel.insertChart']))
  const action = { operation: 'excel.insertChart', request: 'one', type: 'Line' }
  const approved = accepted(f.pane.approveEdit(f.selection, f.provider, action))
  action.type = 'Pie'
  expect(approved.discover()).toEqual(['excel.insertChart'])
  expect(await approved.invoke('excel.insertChart', 'two')).toMatchObject({ refused: 'not_allowed' })
  const run = () => approved.invoke('excel.insertChart', 'one')
  expect(await Promise.all([run(), run()])).toMatchObject([{ name: 'Local' }, { name: 'Local' }])
  expect(f.writes).toEqual(['Line'])
  const g = await excel()
  const expired = accepted(g.pane.approveEdit(g.selection, g.provider, action))
  g.context.sync = async () => { g.current.editor = false }
  expect(await expired.invoke(action.operation, 'one')).toMatchObject({ refused: 'host_unavailable' })
  expect(g.writes).toEqual([])
})

test('L01 binds the reviewed Excel source and detaches only that approved definition [cap:EXCEL-BINDRANGE] [cap:EXCEL-DETACH]', async () => {
  const f = await excel()
  expect(f.pane.editChoices).toEqual(expect.arrayContaining(['excel.bindRange', 'excel.detach']))
  const source = { instance: 'file', chart: 'chart', binding: 'lines', key: 'Item', values: ['Revenue'] }
  const action = { operation: 'excel.bindRange', request: 'one', source }
  const approved = accepted(f.pane.approveEdit(f.selection, f.provider, action))
  source.values[0] = 'Other'
  const result = await approved.invoke(action.operation, 'one')
  expect(result).toMatchObject({ chart: 'chart', key: 'Item', values: ['Revenue'] })
  expect(JSON.stringify(result)).not.toContain('Books')
  expect(await approved.invoke(action.operation, 'one')).toEqual(result)
  expect(f.writes).toEqual(['bind'])
  const detach = { operation: 'excel.detach', request: 'two', definition: result }
  f.current.instance = 'copy'
  expect(f.pane.approveEdit(f.selection, f.provider, detach)).toMatchObject({ refused: 'not_allowed' })
  f.current.instance = 'file'
  const drop = accepted(f.pane.approveEdit(f.selection, f.provider, detach))
  expect(await drop.invoke(detach.operation, 'two')).toMatchObject({ restore: { sheet: 'tab' } })
  expect(f.links.size).toBe(0)
})

test('L07 scopes PowerPoint selection, repair and image refresh to individual approved requests [cap:POWERPOINT-SELECT] [cap:POWERPOINT-REPAIR] [cap:POWERPOINT-REFRESH] [cap:HOST-2219]', async () => {
  const f = grant('PowerPoint'), edited: string[] = []
  const shape = { id: '42', type: 'GeometricShape', name: 'Net', load() {}, fill: { setImage() { edited.push('refresh') } } }
  const links: { readonly id: string }[] = []
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [{ id: '256', setSelectedShapes() { edited.push('select') } }] }),
    getSelectedShapes: () => ({ load() {}, items: [shape] }),
    bindings: { load() {}, items: links, getItem: () => ({ getShape: () => shape }), add(_target: unknown, _kind: string, id: string) { links.push({ id }); edited.push('repair') } },
  }
  const runtime: PowerPointRuntime = { run: async (action) => action({ presentation, sync: async () => {} }) }
  const pane = accepted(await openPowerPoint(f.office, runtime)), selected = accepted(await pane.inspect())
  expect(pane.editChoices).toEqual(expect.arrayContaining(['powerpoint.select', 'powerpoint.repair', 'powerpoint.refresh']))
  const image = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  for (const action of [
    { operation: 'powerpoint.select', request: 'one' },
    { operation: 'powerpoint.repair', request: 'two', binding: 'fresh' },
    { operation: 'powerpoint.refresh', request: 'three', binding: 'fresh', image },
  ]) {
    const approval = accepted(pane.approveEdit(selected, f.provider, action))
    expect(approval.discover()).toEqual([action.operation])
    const run = () => approval.invoke(action.operation, action.request)
    const first = await run()
    expect(isRefusal(first)).toBe(false)
    expect(await run()).toEqual(first)
    approval.revoke()
    expect(await run()).toMatchObject({ refused: 'host_unavailable' })
  }
  expect(edited).toEqual(['select', 'repair', 'refresh'])
})

test('U05 withdraws every Excel read and edit on a provider clock rollback [cap:EXCEL-INSERTCHART] [cap:EXCEL-BINDRANGE] [cap:EXCEL-DETACH] [cap:EXCEL-INSPECTSELECTION] [cap:EXCEL-PREVIEWPUBLISH]', async () => {
  const f = await excel()
  f.provider.expires = 10
  const source = { instance: 'file', chart: 'chart', binding: 'lines', key: 'Item', values: ['Revenue'] }
  const grants = [
    accepted(f.pane.approveRead(f.selection, f.provider, { inspect: true, columns: [0, 1] })),
    accepted(f.pane.approveEdit(f.selection, f.provider, { operation: 'excel.insertChart', request: 'one', type: 'Line' })),
    accepted(f.pane.approveEdit(f.selection, f.provider, { operation: 'excel.bindRange', request: 'one', source })),
    accepted(f.pane.approveEdit(f.selection, f.provider, { operation: 'excel.detach', request: 'one', definition: { ...source, sheet: 'tab', schema: 1, revision: 1 } })),
  ]
  f.current.now = 8
  const discover = () => grants.flatMap((item) => item.discover())
  expect(discover()).toEqual(['excel.inspectSelection', 'excel.previewPublish', 'excel.insertChart', 'excel.bindRange', 'excel.detach'])
  f.current.now = 5
  expect(discover()).toEqual([])
  f.current.now = 9
  expect(discover()).toEqual([])
  expect(f.writes).toEqual([])
})

test('U05 withdraws PowerPoint reads and edits on a provider clock rollback [cap:POWERPOINT-INSPECT] [cap:POWERPOINT-SELECT] [cap:POWERPOINT-REPAIR] [cap:POWERPOINT-REFRESH] [cap:HOST-2219]', async () => {
  const f = grant('PowerPoint')
  f.provider.expires = 10
  const shape = { id: '42', type: 'GeometricShape', name: 'Net', load() {}, fill: { setImage() {} } }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [{ id: '256', setSelectedShapes() {} }] }),
    getSelectedShapes: () => ({ load() {}, items: [shape] }),
  }
  const runtime: PowerPointRuntime = { run: async (action) => action({ presentation, sync: async () => {} }) }
  const pane = accepted(await openPowerPoint(f.office, runtime)), selected = accepted(await pane.inspect())
  const grants = [
    accepted(pane.approveRead(selected, f.provider)),
    accepted(pane.approveEdit(selected, f.provider, { operation: 'powerpoint.select', request: 'one' })),
    accepted(pane.approveEdit(selected, f.provider, { operation: 'powerpoint.repair', request: 'two', binding: 'fresh' })),
    accepted(pane.approveEdit(selected, f.provider, { operation: 'powerpoint.refresh', request: 'three', binding: 'fresh', image: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=' })),
  ]
  f.current.now = 8
  const discover = () => grants.flatMap((item) => item.discover())
  expect(discover()).toEqual(['powerpoint.inspect', 'powerpoint.select', 'powerpoint.repair', 'powerpoint.refresh'])
  f.current.now = 5
  expect(discover()).toEqual([])
  f.current.now = 9
  expect(discover()).toEqual([])
})
