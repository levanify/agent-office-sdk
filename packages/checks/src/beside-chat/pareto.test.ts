import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 H14 inserts a Pareto chart through the deck editor and reranks the PPTX through MCP', async () => {
  const announced = Object.fromEntries(['addSlide', 'addChart', 'setChartData', 'setSeries'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Priorities', in: shared }))
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const xml = async (): Promise<string> => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((p) => p.startsWith('ppt/charts/chart') && p.endsWith('.xml')) ?? '') ?? ''
    }
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('button', { name: 'Chart', exact: true }).first().click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('pareto', { timeout: 8000 })
    await dialog.getByLabel('Threshold percent').fill('80')
    const data = dialog.getByLabel('Category data'), add = dialog.getByRole('button', { name: 'Add', exact: true })
    await data.fill('Issue,Cases\nA,2\nB,-5\nC,3')
    expect(await add.isDisabled()).toBe(true)
    await data.fill('Issue,Cases\nA,2\nB,5\nC,3')
    await add.click()
    await until(xml, expect.stringContaining('Cumulative share'), 12)
    expect(await xml()).toMatch(/<c:v>B<\/c:v>.*<c:v>C<\/c:v>.*<c:v>A<\/c:v>/s)
    const chart = 'Slide 1/Chart 1'
    await http.edit(id, [{ edit: 'setSeries', chart, series: 'Cases', points: [{ point: 'A', colour: '#CC5500' }] }])
    await mcp.edit(id, [{ edit: 'setChartData', chart, data: { labels: ['A', 'B', 'C'], series: [{ name: 'Cases', values: [6, 2, 2] }] } }])
    const after = await xml()
    expect(after).toMatch(/<c:v>A<\/c:v>.*<c:v>B<\/c:v>.*<c:v>C<\/c:v>/s)
    expect(after).toContain('CC5500')
    expect(after).toContain('Threshold')
    expect(after).toContain('<c:v>0.6</c:v>')
  } finally { await site.close() }
}, 90_000)
