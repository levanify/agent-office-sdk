import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn, joins } from './test-office.ts'

it('H16 discovers linked cluster controls and follows a marked ID through a source sort over HTTP and MCP [cap:BINDING-1] [cap:TC03]', async () => {
  const files = await openFiles(), { acme, boss, origin } = files
  try {
    const author = await agentOf(boss), http = overHttp(author, origin).caller, mcp = overMcp(author, origin)
    const viewer = overMcp(await agentOf(await joins(files.office, acme, 'reader', 'viewer')), origin)
    const model = await sheetWith(boss, 'Sales', [['ID', 'Region', 'Sales', 'Cost'], ['e', 'East', 5, 2], ['w', 'East', 2, 1]], acme.shared)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Costs', in: acme.shared })), chart = 'Slide 1/Markets'
    const detail = { id, what: 'capabilities', place: 'setChartStyle' }
    expect(await http.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'allowed', schema: { properties: { gap: { maximum: 500 }, overlap: { minimum: -100 } } } }] })
    expect(await viewer.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
    expect(await mcp.do('fetch', { ...detail, place: 'addChart' })).toMatchObject({ operations: [{ schema: { properties: { data: { properties: { ids: { type: 'string' } } } } } }] })
    const sourceRevision = (await http.read(model, { place: 'Sheet1!A2:D3' }))['revision']
    const data = { artifact: model, sourceRevision, ids: 'Sheet1!A2:A3', labels: 'Sheet1!B2:B3', series: [{ name: 'Sales', values: 'Sheet1!C2:C3' }, { name: 'Cost', values: 'Sheet1!D2:D3' }] }
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await mcp.edit(id, [{ edit: 'addChart', on: 'Slide 1', name: 'Markets', kind: 'column', data }])
    const style = { edit: 'setChartStyle', chart, gap: 55, overlap: -15 }
    expect(await viewer.tryEdit(id, [style])).toHaveProperty('refused')
    await http.edit(id, [style, { edit: 'setSeries', chart, series: 'Cost', points: [{ point: 1, colour: '#C00000', label: 'Tracked' }] }])
    const readMark = async () => {
      const pptx = OfficePackage.open(await given(boss, id))
      const xml = pptx.text(pptx.paths.find((p) => p.startsWith('ppt/charts/chart') && p.endsWith('.xml')) ?? '') ?? ''
      expect(xml).toContain('<c:gapWidth val="55"')
      expect(xml).toContain('<c:overlap val="-15"')
      return xml.match(/<c:dLbl>.*?<\/c:dLbl>/gs)?.find((part) => part.includes('Tracked'))?.match(/<c:idx val="(\d+)"/)?.[1]
    }
    expect(await readMark()).toBe('0')
    await http.edit(model, [{ edit: 'sort', range: 'Sheet1!A1:D3', by: [{ column: 'Sales' }] }])
    expect(await mcp.tryEdit(id, [{ edit: 'setChartData', chart, data }])).toHaveProperty('refused', 'invalid')
    const update = await mcp.edit(id, [{ edit: 'updateLinks', links: [chart] }])
    expect(await readMark()).toBe('1')
    await http.do('undo', { of: [idIn(update, 'change')] })
    expect(await readMark()).toBe('0')
  } finally { await files.close() }
}, 120_000)
