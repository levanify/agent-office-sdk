import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('H03 L09 updates the size of a linked bubble, preserves manual colour in PPTX and takes the refresh back across transports', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const agent = await agentOf(boss), mcp = overMcp(agent, origin), http = overHttp(agent, origin).caller
    const model = await sheetWith(boss, 'Markets', [['Region', 'X', 'Y', 'Size'], ['East', 12, 6, 90], ['West', 15, 8, 70], ['South', 17, 4, 30]], acme.shared)
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Linked points', in: acme.shared }))
    const chart = 'Slide 1/Markets', points = [{ name: 'Market', x: 'Sheet1!B2:B4', y: 'Sheet1!C2:C4', size: 'Sheet1!D2:D4', texts: 'Sheet1!A2:A4' }]
    await http.edit(deck, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await mcp.edit(deck, [{ edit: 'addChart', on: 'Slide 1', kind: 'bubble', name: 'Markets', data: { artifact: model, points } }])
    await http.edit(deck, [{ edit: 'setSeries', chart, series: 'Market', colour: '#C00000' }])
    const sizes = async () => {
      const pptx = OfficePackage.open(await given(boss, deck))
      const xml = pptx.text(pptx.paths.find((p) => p.startsWith('ppt/charts/chart') && p.endsWith('.xml')) ?? '')
      expect(xml).toContain('C00000')
      expect(xml).toContain('East')
      return xml?.match(/<c:bubbleSize>.*?<\/c:bubbleSize>/s)?.[0]
    }
    const before = await sizes()
    expect(before).toContain('>90<')
    await http.edit(model, [{ edit: 'setCells', at: 'Sheet1!D2', values: [[125]] }])
    const update = await mcp.edit(deck, [{ edit: 'updateLinks', links: [chart] }])
    expect(await sizes()).toContain('>125<')
    await http.do('undo', { of: [idIn(update, 'change')] })
    expect(await sizes()).toEqual(before)
  } finally { await files.close() }
}, 120_000)

it('H03 L09 pins the preview revision and moves point styling by ID after a source sort over HTTP and MCP', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const agent = await agentOf(boss), mcp = overMcp(agent, origin), http = overHttp(agent, origin).caller
    const model = await sheetWith(boss, 'Companies', [['Name', 'X', 'Y', 'Size', 'ID'], ['East', 15, 6, 90, 'e'], ['East', 12, 8, 70, 'w']], acme.shared)
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Keyed points', in: acme.shared }))
    const chart = 'Slide 1/Companies', points = [{ name: 'Market', x: 'Sheet1!B2:B3', y: 'Sheet1!C2:C3', size: 'Sheet1!D2:D3', texts: 'Sheet1!A2:A3', ids: 'Sheet1!E2:E3' }]
    const sourceRevision = (await http.read(model, { place: 'Sheet1!A2:A3' }))['revision']
    const add = { edit: 'addChart', on: 'Slide 1', kind: 'bubble', name: 'Companies', data: { artifact: model, points, sourceRevision } }
    await http.edit(deck, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await mcp.edit(deck, [add])
    await http.edit(deck, [{ edit: 'setSeries', chart, series: 'Market', points: [{ point: 1, colour: '#C00000', label: 'Target' }] }])
    const mark = async () => {
      const pptx = OfficePackage.open(await given(boss, deck))
      const xml = pptx.text(pptx.paths.find((p) => p.startsWith('ppt/charts/chart') && p.endsWith('.xml')) ?? '') ?? ''
      expect(xml).toContain('C00000')
      expect(xml).toContain('Target')
      const index = (part: string | undefined) => part?.match(/<c:idx val="([0-9]+)"/)?.[1]
      const highlight = xml.match(/<c:dPt>.*?<\/c:dPt>/gs)?.find((part) => part.includes('C00000'))
      const label = xml.match(/<c:dLbl>.*?<\/c:dLbl>/gs)?.find((part) => part.includes('Target'))
      return [index(highlight), index(label)]
    }
    expect(await mark()).toEqual(['0', '0'])
    await http.edit(model, [{ edit: 'sort', range: 'Sheet1!A1:E3', by: [{ column: 'X' }] }, { edit: 'setCells', at: 'Sheet1!D3', values: [[125]] }])
    expect(await mcp.tryEdit(deck, [{ edit: 'setChartData', chart, data: add.data }])).toHaveProperty('refused', 'invalid')
    const update = await mcp.edit(deck, [{ edit: 'updateLinks', links: [chart], oldIsFine: true }])
    expect(await mark()).toEqual(['1', '1'])
    await http.do('undo', { of: [idIn(update, 'change')] })
    expect(await mark()).toEqual(['0', '0'])
  } finally { await files.close() }
}, 120_000)
