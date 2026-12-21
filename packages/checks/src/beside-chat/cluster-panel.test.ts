import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function comparison(align: boolean) {
  const announced = Object.fromEntries(['setCells', 'addChart', 'addSeries', 'setSeries', 'setChartStyle'].map((name) => ['edit spreadsheet ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Comparison', in: shared }))
    const xml = async () => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)) ?? '') ?? ''
    }
    const values = [['Region', 'Revenue', 'Cost', 'Margin'], ['East', 1000, 900, 0.1], ['West', 2000, 1400, 0.3]]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, { edit: 'addChart', on: 'Sheet1!E2', kind: 'column', data: { range: 'Sheet1!A1:D3', seriesIn: 'columns' } }])
    const { page } = await site.as(boss, `/files/${id}`)
    const grid = await page.getByRole('grid').boundingBox()
    if (grid === null) throw new Error('No grid')
    await page.mouse.dblclick(grid.x + 34 + 4 * 64 + 40, grid.y + 120)
    const look = page.getByRole('region', { name: 'Look', exact: true }), gap = look.getByLabel('Between the bars'), overlap = look.getByLabel('Overlap')
    expect(await gap.inputValue({ timeout: 8000 })).toBe('80')
    await gap.fill('501')
    await gap.press('Enter')
    await until(() => gap.inputValue(), '80')
    await gap.fill('45')
    await gap.press('Enter')
    await until(xml, expect.stringContaining('<c:gapWidth val="45"'), 10)
    await overlap.fill('-25')
    await overlap.press('Enter')
    await until(xml, expect.stringContaining('<c:overlap val="-25"'), 10)
    const aligned = look.getByRole('checkbox', { name: 'Align outside labels' })
    if (align) {
      await aligned.check()
      await until(xml, expect.stringContaining('<ao:alignClusterLabels'), 10)
    }
    const panel = page.getByRole('region', { name: 'Series', exact: true })
    const series = panel.getByRole('combobox', { name: 'Series', exact: true }), axis = panel.getByLabel('Measured on')
    expect(await series.getByRole('option').allTextContents()).toEqual(['Revenue', 'Cost', 'Margin'])
    await series.selectOption({ label: 'Margin' })
    await panel.getByRole('button', { name: 'Add its average' }).click()
    await until(xml, expect.stringContaining('Average of Margin'), 10)
    await series.selectOption({ label: 'Margin' })
    await panel.getByLabel('Drawn as').selectOption('line')
    await until(async () => (await xml()).match(/<c:barChart>.*?<\/c:barChart>/s)?.[0].includes('Margin'), false, 10)
    await series.selectOption({ label: 'Margin' })
    if (align) {
      await panel.getByLabel('Missing values on this line').selectOption('joined')
      await until(xml, expect.stringMatching(/<ao:lineBlanks[^>]*val="joined"/), 10)
    }
    await axis.selectOption('second')
    await until(async () => (await xml()).match(/<c:valAx>/g)?.length, 2, 10)
    await series.selectOption({ label: 'Average of Margin' })
    expect(await axis.inputValue()).toBe('second')
    expect(await aligned.isChecked()).toBe(align)
    await series.selectOption({ label: 'Margin' })
    if (align) expect(await panel.getByLabel('Missing values on this line').inputValue()).toBe('joined')
    const saved = await xml()
    if (align) expect(saved).toContain('<ao:alignClusterLabels')
    if (align) expect(saved).toMatch(/<ao:lineBlanks[^>]*val="joined"/)
    expect(saved.match(/<c:lineChart>/g)).toHaveLength(1)
    expect(saved).toMatch(/<c:barChart>.*?<c:gapWidth val="45".*?<c:overlap val="-25".*?<\/c:barChart>/s)
    return saved
  } finally { await site.close() }
}

it('H14 S22 H06 edits spacing and moves a margin comparison to a second scale in the grid [cap:TC03] [cap:TC11]', async () => {
  expect(await comparison(false)).not.toContain('<ao:alignClusterLabels')
}, 90_000)

it('H14 S22 H06 edits spacing and moves a margin comparison to a second scale in the grid [cap:TC03] [cap:TC11] [cap:TC10]', async () => {
  expect(await comparison(true)).toContain('<ao:alignClusterLabels')
}, 90_000)
