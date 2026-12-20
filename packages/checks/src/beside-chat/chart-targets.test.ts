import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

for (const type of ['deck', 'spreadsheet'] as const) it(`D12 S22 H14 picks the painted bar and edits its own label in the saved ${type}`, async () => {
  const announced = Object.fromEntries([type === 'deck' ? 'addSlide' : 'setCells', 'addChart', 'setSeries'].map((name) => [`edit ${type} ${name}`, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type, title: 'Sales by region', in: shared }))
    if (type === 'deck') {
      const data = { labels: ['North', 'South'], series: [{ name: 'Sales', values: [4, 8] }, { name: 'Cost', values: [1, 5] }] }
      await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
      await http.edit(id, [{ edit: 'addChart', on: 'Slide 1', name: 'Sales', kind: 'column', data }])
    } else {
      const values = [['Region', 'Sales', 'Cost'], ['North', 4, 1], ['South', 8, 5]]
      await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, { edit: 'addChart', on: 'Sheet1!E2', kind: 'column', data: { range: 'Sheet1!A1:C3' } }])
    }
    await http.edit(id, [{ edit: 'setSeries', chart: type === 'deck' ? 'Slide 1/Sales' : 'Sheet1!Chart 1', series: 'Cost', points: [{ point: 'South', colour: '#CC5500' }] }])
    const { page } = await site.as(boss, `/files/${id}`)
    const painted = await page.waitForFunction((selector) => {
      const canvas = document.querySelector(selector)
      if (!(canvas instanceof HTMLCanvasElement)) return undefined
      const { width, height } = canvas, pixels = canvas.getContext('2d')?.getImageData(0, 0, width, height).data
      if (pixels === undefined) return undefined
      let count = 0, x = 0, y = 0
      for (let i = 0; i < pixels.length; i += 4) if (pixels[i] === 204 && pixels[i + 1] === 85 && pixels[i + 2] === 0) {
        count++
        x += i / 4 % width
        y += Math.floor(i / 4 / width)
      }
      const box = canvas.getBoundingClientRect()
      return count < 100 ? undefined : { x: box.x + x / count * box.width / width, y: box.y + y / count * box.height / height }
    }, type === 'deck' ? '.ao-slide-picture' : '.ao-grid-picture', { timeout: 10000 })
    const spot = await painted.jsonValue()
    if (spot === undefined) throw new Error('Missing bar')
    await page.mouse.dblclick(spot.x, spot.y)
    const mark = page.getByRole('region', { name: 'One mark' })
    expect(await mark.getByRole('combobox', { name: 'Mark', exact: true }).inputValue({ timeout: 6000 })).toBe('2')
    expect(await mark.getByRole('combobox', { name: 'In', exact: true }).inputValue()).toBe('2')
    expect(await page.getByRole('combobox', { name: 'Series', exact: true }).inputValue()).toBe('1')
    const series = mark.getByRole('combobox', { name: 'In', exact: true }), point = mark.getByRole('combobox', { name: 'Mark', exact: true })
    await page.keyboard.press('Alt+ArrowLeft')
    expect(await point.inputValue()).toBe('1')
    await page.keyboard.press('Alt+ArrowUp')
    expect(await series.inputValue()).toBe('1')
    await page.keyboard.press('Alt+ArrowRight')
    await page.keyboard.press('Alt+ArrowDown')
    expect(await point.inputValue()).toBe('2')
    expect(await series.inputValue()).toBe('2')
    const label = mark.getByLabel('Its own label')
    await label.fill('South costs')
    await label.press('Enter')
    await until(async () => {
      const file = OfficePackage.open(await given(boss, id))
      return file.text(file.paths.find((p) => p.startsWith(type === 'deck' ? 'ppt/charts/chart' : 'xl/charts/chart') && p.endsWith('.xml')) ?? '') ?? ''
    }, expect.stringMatching(/Cost[\s\S]*<c:dLbl><c:idx val="1"[\s\S]*South costs/), 12)
  } finally { await site.close() }
}, 90_000)
