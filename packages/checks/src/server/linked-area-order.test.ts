import { readDeck } from '@office/deck'
import { chartSays, openChart } from '@office/draw'
import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn, joins } from './test-office.ts'

it('H09 keeps linked area data with the correct layer after a reversal and refresh over MCP [cap:TC08]', async () => {
  const files = await openFiles(), { acme, boss, origin } = files
  try {
    const author = await agentOf(boss), http = overHttp(author, origin).caller, mcp = overMcp(author, origin)
    const viewer = overMcp(await agentOf(await joins(files.office, acme, 'reader', 'viewer')), origin)
    const model = await sheetWith(boss, 'Source', [['Period', 'Sales', 'Cost'], ['First', 5, 2], ['Second', 2, 1]], acme.shared)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Layers', in: acme.shared })), chart = 'Slide 1/Layers'
    const detail = { id, what: 'capabilities', place: 'moveSeries' }
    expect(JSON.stringify(await http.do('fetch', detail))).toContain('reverse')
    expect(await viewer.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
    const sourceRevision = (await http.read(model, { place: 'Sheet1!A2:C3' }))['revision']
    const data = { artifact: model, sourceRevision, labels: 'Sheet1!A2:A3', series: [{ name: 'Sales', values: 'Sheet1!B2:B3' }, { name: 'Cost', values: 'Sheet1!C2:C3' }] }
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await mcp.edit(id, [{ edit: 'addChart', on: 'Slide 1', name: 'Layers', kind: 'stacked_area', data }])
    const reverse = { edit: 'moveSeries', chart, series: 'all', to: 'reverse' }
    expect(await viewer.tryEdit(id, [reverse])).toHaveProperty('refused')
    const read = async () => {
      const { deck } = readDeck(await given(boss, id), 'Layers'), key = deck.charts.find(chart)
      if (isRefusal(key)) throw new Error(key.message)
      const native = deck.charts.files(key)
      if (native === undefined) throw new Error('Missing exported chart')
      const opened = openChart(native)
      if (opened.kind === 'kept') throw new Error(opened.why)
      return chartSays(opened.chart)
    }
    await mcp.edit(id, [reverse])
    expect((await read()).columns).toEqual(['Label', 'Cost', 'Sales'])
    await http.edit(model, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[92, 18]] }])
    const update = await mcp.edit(id, [{ edit: 'updateLinks', links: [chart] }])
    expect((await read()).rows[0]).toEqual(['First', '18', '92'])
    await http.do('undo', { of: [idIn(update, 'change')] })
    expect((await read()).rows[0]).toEqual(['First', '2', '5'])
  } finally { await files.close() }
}, 120_000)
