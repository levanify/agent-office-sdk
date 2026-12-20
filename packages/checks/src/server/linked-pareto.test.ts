import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('H03 L09 refreshes an authorized category range, follows its highlight and rolls the Pareto order back together', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss), mcp = overMcp(auth, origin), http = overHttp(auth, origin).caller
    const model = await sheetWith(boss, 'Issues', [['Type', 'Cases'], ['A', 2], ['B', 5], ['C', 3]], acme.shared)
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Case analysis', in: acme.shared }))
    const chart = 'Slide 1/Priorities', data = { artifact: model, range: 'Sheet1!A1:B4', seriesIn: 'columns' }
    await http.edit(deck, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await mcp.edit(deck, [{ edit: 'addChart', on: 'Slide 1', name: 'Priorities', kind: 'combo', pareto: { threshold: 0.8 }, data }])
    await http.edit(deck, [{ edit: 'setSeries', chart, series: 'Cases', points: [{ point: 'A', colour: '#CC5500' }] }])
    const saved = async (): Promise<string> => {
      const file = OfficePackage.open(await given(boss, deck))
      const xml = file.text(file.paths.find((p) => p.startsWith('ppt/charts/chart') && p.endsWith('.xml')) ?? '') ?? ''
      expect(xml).toContain('CC5500')
      return xml
    }
    const before = await saved()
    expect(before).toMatch(/<c:v>B<\/c:v>.*<c:v>C<\/c:v>.*<c:v>A<\/c:v>/s)
    await http.edit(model, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[6], [2], [2]] }])
    const change = await mcp.edit(deck, [{ edit: 'updateLinks', links: [chart] }])
    const next = await saved()
    expect(next).toMatch(/<c:v>A<\/c:v>.*<c:v>B<\/c:v>.*<c:v>C<\/c:v>/s)
    expect(next).toContain('<c:v>0.6</c:v>')
    await http.do('undo', { of: [idIn(change, 'change')] })
    expect(await saved()).toEqual(before)
    await mcp.edit(model, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[-1]] }])
    expect(await http.tryEdit(deck, [{ edit: 'updateLinks', links: [chart] }])).toHaveProperty('refused')
    expect(await saved()).toEqual(before)
  } finally { await files.close() }
}, 120_000)
