import { isRefusal } from '@office/core'
import { readDeck, shapesOn, valueAt } from '@office/deck'
import { chartSays, openChart } from '@office/draw'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { agentOf, idIn, joins } from './test-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'

it('L01 L04 refreshes and undoes a table and chart together from one model over HTTP and MCP [cap:SL-33]', async () => {
  const files = await openFiles(),
    { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss),
      http = overHttp(auth, origin).caller,
      mcp = overMcp(auth, origin)
    const viewer = overMcp(await agentOf(await joins(files.office, acme, 'reader', 'viewer')), origin)
    const model = await sheetWith(
      boss,
      'Source',
      [
        ['Quarter', 'Amount'],
        ['First', 45],
        ['Second', 72],
      ],
      acme.shared,
    )
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Review', in: acme.shared }))
    const table = 'Slide 1/Results',
      chart = 'Slide 1/Trend'
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await mcp.edit(id, [
      {
        edit: 'addTable',
        name: 'Results',
        slide: 'Slide 1',
        rows: 3,
        columns: 2,
        position: { x: 10, y: 10, width: 200 },
      },
    ])
    const source = {
      artifact: model,
      range: 'Sheet1!A1:B3',
      sourceRevision: (await http.read(model, { place: 'Sheet1!A1:B3' }))['revision'],
    }
    const map = { edit: 'setTableCells', table, cells: 'all', source }
    const detail = { id, what: 'capabilities', place: map.edit }
    expect(await mcp.do('fetch', detail)).toMatchObject({
      operations: [
        { permission: 'allowed', schema: { properties: { source: { properties: { range: { type: 'string' } } } } } },
      ],
    })
    expect(await viewer.tryEdit(id, [map])).toHaveProperty('refused')
    await mcp.edit(id, [map])
    await http.edit(id, [
      { edit: 'addChart', name: 'Trend', on: 'Slide 1', kind: 'column', data: { ...source, seriesIn: 'columns' } },
    ])
    const report = async () => {
      const { deck } = readDeck(await given(boss, id), 'Review')
      const key = deck.charts.find(chart)
      if (isRefusal(key)) throw new Error(key.message)
      const native = deck.charts.files(key)
      if (native === undefined) throw new Error('Missing exported chart')
      const opened = openChart(native)
      if (opened.kind === 'kept') throw new Error(opened.why)
      return {
        shapes: shapesOn(deck.tree(deck.slides[0]?.path ?? '')).map((s) => s.name),
        rows: valueAt(deck, table)?.shown,
        chart: chartSays(opened.chart).rows,
      }
    }
    const values = (n: string) => ({
      shapes: ['Results', 'Trend'],
      rows: [
        ['Quarter', 'Amount'],
        ['First', n],
        ['Second', '72'],
      ],
      chart: [
        ['First', n],
        ['Second', '72'],
      ],
    })
    expect(await report()).toEqual(values('45'))
    await http.edit(model, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[82]] }])
    const revision = (await http.read(model, { place: 'Sheet1!B2' }))['revision']
    expect(await http.tryEdit(id, [map])).toHaveProperty('refused', 'invalid')
    expect(await mcp.tryEdit(id, [{ edit: 'updateLinks', links: [table, 'Slide 1/Missing'] }])).toHaveProperty(
      'refused',
    )
    expect(await report()).toEqual(values('45'))
    const update = await http.edit(id, [{ edit: 'updateLinks', links: [table, chart] }])
    expect(await report()).toEqual(values('82'))
    await mcp.do('undo', { of: [idIn(update, 'change')] })
    expect(await report()).toEqual(values('45'))
    expect(await http.read(model, { place: 'Sheet1!B2' })).toMatchObject({ revision, cells: [[{ value: 82 }]] })
  } finally {
    await files.close()
  }
}, 120000)
