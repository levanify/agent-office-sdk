import { expect, it } from 'vitest'
import { seriesPoints } from '../charts/points-of-series.ts'
import { chartInFile } from '../charts/uploaded-chart.ts'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function change(type: 'spreadsheet' | 'deck') {
  const announced = Object.fromEntries(
    ['addChart', 'setSeries', type === 'deck' ? 'addSlide' : 'setCells'].map((name) => [
      'edit ' + type + ' ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type, title: 'Margin', in: shared }))
    const chart = type === 'deck' ? 'Slide 1/Margin' : 'Sheet1!Chart 1'
    const on = type === 'deck' ? 'Slide 1' : 'Sheet1!E2'
    const data = {
      labels: [3, 7, 11],
      series: [
        { name: 'Sales', values: [10, 20, 30] },
        { name: 'Costs', values: [5, 8, 18] },
      ],
    }
    if (type === 'deck') await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await http.edit(id, [
      { edit: 'addChart', kind: 'column', on, ...(type === 'deck' ? { name: 'Margin' } : {}), data },
    ])
    await mcp.edit(id, [
      { edit: 'setSeries', chart, series: 'Costs', points: [{ point: 2, colour: '#CA1234', label: 'Check margin' }] },
    ])
    const read = async () => {
      const bytes = await given(boss, id)
      const loaded = type === 'deck' ? chartInFile.deck(bytes, chart) : chartInFile.sheet(bytes, chart)
      const current = loaded.chart()
      return { kind: current.spec.plot.kind, marks: seriesPoints(current, 'Costs') }
    }
    const { page } = await site.as(boss, '/files/' + id)
    if (type === 'deck') await page.locator('.ao-slide-scroll').first().dblclick({ timeout: 12000 })
    else {
      const grid = await page.getByRole('grid').boundingBox()
      if (grid === null) throw new Error('Grid unavailable')
      await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
    }
    const kind = page
      .getByRole('region', { name: 'Chart', exact: true })
      .getByRole('combobox', { name: 'Kind', exact: true })
    await kind.waitFor({ timeout: 8000 })
    const names = () => kind.locator('option').allTextContents()
    expect(await names()).toContain('Points')
    await kind.selectOption({ label: 'Points' })
    await until(read, { kind: 'dots', marks: ['1 colour label'] }, 12)
    expect(await names()).toContain('Columns')
    await kind.selectOption({ label: 'Columns' })
    await until(read, { kind: 'axes', marks: ['1 colour label'] }, 12)
    return await kind.inputValue()
  } finally {
    await site.close()
  }
}
it('H05 S22 switches numeric spreadsheet columns to points and back in the chart panel [cap:SH-55]', async () => {
  expect(await change('spreadsheet')).toBe('column')
}, 90000)
it('H05 D12 switches numeric deck columns to points and back in the chart panel [cap:SL-32]', async () => {
  expect(await change('deck')).toBe('column')
}, 90000)
