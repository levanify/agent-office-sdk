import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 H04 keeps the line selected when moving it in a mixed deck chart and saves the agent order [cap:SL-32]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addChart', 'setSeries', 'moveSeries', 'setChartData'].map((name) => [
      'edit deck ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Quarterly totals', in: shared }))
    const chart = 'Slide 1/Targets'
    const data = {
      labels: ['North', 'South'],
      series: [
        { name: 'Sales', values: [91, 88] },
        { name: 'Costs', values: [34, 40] },
        { name: 'Actual', values: [7, 8] },
        { name: 'Plan', values: [9, 10] },
      ],
    }
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    await http.edit(id, [{ edit: 'addChart', on: 'Slide 1', name: 'Targets', kind: 'combo', data }])
    await http.edit(id, [{ edit: 'setSeries', chart, series: 'Actual', kind: 'line', axis: 'second' }])
    const savedChart = async () => {
      const file = OfficePackage.open(await given(boss, id))
      const xml = file.text(file.paths.find((p) => p.startsWith('ppt/charts/chart') && p.endsWith('.xml')) ?? '') ?? ''
      return xml
    }
    const savedOrder = async () => (await savedChart()).match(/Sales|Costs|Plan|Actual/g)
    const original = ['Sales', 'Costs', 'Plan', 'Actual'],
      moved = ['Sales', 'Costs', 'Actual', 'Plan']
    expect(await savedOrder()).toEqual(original)
    const { page } = await site.as(boss, '/files/' + id)
    await page.locator('.ao-slide-scroll').first().dblclick({ timeout: 10000 })
    const panel = page.getByRole('region', { name: 'Series', exact: true }),
      select = panel.getByRole('combobox', { name: 'Series', exact: true })
    await select.selectOption({ label: 'Actual' }, { timeout: 8000 })
    const before = panel.getByRole('button', { name: 'Move before', exact: true }),
      after = panel.getByRole('button', { name: 'Move after', exact: true })
    await before.click()
    expect(await panel.getByLabel('Name', { exact: true }).inputValue()).toBe('Actual')
    expect(await before.isDisabled()).toBe(true)
    expect(await after.isDisabled()).toBe(false)
    await until(savedOrder, moved, 12)
    await page.getByLabel('Actual, row 1', { exact: true }).fill('17')
    await page.getByRole('button', { name: 'Use these numbers', exact: true }).click()
    await until(savedChart, expect.stringMatching(/Actual.*?<c:v>17<\/c:v>.*?Plan/s), 12)
    await after.click()
    await until(savedOrder, original, 12)
    expect(await after.isDisabled()).toBe(true)
    await mcp.edit(id, [{ edit: 'moveSeries', chart, series: 'Actual', to: 'earlier' }])
    expect(await savedOrder()).toEqual(moved)
    await http.edit(id, [{ edit: 'moveSeries', chart, series: 'Actual', to: 'later' }])
    expect(await savedOrder()).toEqual(original)
  } finally {
    await site.close()
  }
}, 90000)
