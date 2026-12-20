import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 pastes independent Marimekko weights without losing the totals draft or adding a series [cap:TC07]', async () => {
  const announced = Object.fromEntries(['addSlide', 'addMekko'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss), http = overHttp(auth, site.address).caller
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Shares', in: shared }))
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const xml = async () => {
      const pack = OfficePackage.open(await given(boss, id))
      return pack.text(pack.paths.find((path) => /^ppt\/slides\/[^/]+\.xml$/.test(path)) ?? '') ?? ''
    }
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('button', { name: 'Chart', exact: true }).first().click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('marimekko', { timeout: 8000 })
    const data = dialog.getByLabel('Chart data'), add = dialog.getByRole('button', { name: 'Add', exact: true })
    const totals = 'Market,Width,New\nA,30,10\nB,10,50', explicit = 'Market,Weight,Old,New\nA,3,30,10\nB,1,10,50'
    await data.fill(totals)
    const widths = dialog.getByLabel('Widths from')
    expect(await widths.count()).toBe(1)
    await widths.selectOption({ label: 'Second column' })
    await data.fill('Market,Weight,Old,New\nA,0,30,10\nB,1,10,50')
    expect(await add.isDisabled()).toBe(true)
    await data.fill(explicit)
    await widths.selectOption({ label: 'Category totals' })
    expect(await data.inputValue()).toBe(totals)
    await widths.selectOption({ label: 'Second column' })
    expect(await data.inputValue()).toBe(explicit)
    await add.click()
    await until(xml, expect.stringContaining('A · 75%'), 12)
    expect(await xml()).toContain('B · 25%')
    expect((await xml()).includes('segment 1.3')).toBe(false)
    await overMcp(auth, site.address).edit(id, [{ edit: 'addMekko', slide: 'Slide 1', name: 'Total basis', mode: 'percent', position: { x: 20, y: 40, width: 480, height: 220 }, series: ['Width', 'New'], columns: [{ label: 'A', values: [30, 10] }, { label: 'B', values: [10, 50] }] }])
    const both = await xml()
    expect(both).toContain('A · 40%')
    expect(both).toContain('B · 60%')
    expect(both).toContain('A · 75%')
  } finally { await site.close() }
}, 90_000)
