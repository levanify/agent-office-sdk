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
