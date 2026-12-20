import { readDeck, shapesOn } from '@office/deck'
import { at, numberAt, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 orders unit Mekko widths and folds weighted heights into Other through undo and redo [cap:TC06]', async () => {
  const announced = Object.fromEntries(['addSlide', 'addMekko'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Prices', in: shared }))
    await http.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const shapes = async () => {
      const { deck } = readDeck(await given(boss, id), 'Prices')
      return shapesOn(deck.tree(deck.slides[0]?.path ?? '')).filter((s) => s.name.startsWith('Prices / '))
    }
    const labels = async () => (await shapes()).map((s) => textOf(at(s.element, 'p:txBody')))
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('button', { name: 'Chart', exact: true }).first().click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('mekko', { timeout: 8000 })
    await dialog.getByLabel('Group name').fill('Prices')
    await dialog.getByLabel('Orientation').selectOption('horizontal')
    const data = dialog.getByLabel('Chart data'), values = 'Region,Width,Price\nNorth,2,5\nSouth,3,10\nWest,1,8'
    await data.fill(values)
    const order = dialog.getByLabel('Category order'), cutoff = dialog.getByLabel('Categories before Other'), add = dialog.getByRole('button', { name: 'Add', exact: true })
    expect(await order.count()).toBe(1)
    expect(await order.inputValue()).toBe('input')
    await order.selectOption('total')
    await order.selectOption('width')
    expect(await data.inputValue()).toBe(values)
    for (const bad of ['0', '1.5', '3']) {
      await cutoff.fill(bad)
      expect(await add.isDisabled()).toBe(true)
    }
    await cutoff.fill('')
    expect(await add.isEnabled()).toBe(true)
    await cutoff.fill('1')
    await add.click()
    const expected = ['Price', 'Weighted mean · 8', 'South · 3', '10', 'Other · 3', '6']
    await until(labels, expected, 12)
    const parts = await shapes(), extent = (name: string) => at(parts.find((s) => s.name === 'Prices / segment ' + name)?.element, 'p:spPr', 'a:xfrm', 'a:ext')
    expect(numberAt(extent('1.1'), 'cy')).toBeCloseTo(numberAt(extent('2.1'), 'cy') ?? NaN, -1)
    expect((numberAt(extent('2.1'), 'cx') ?? NaN) / (numberAt(extent('1.1'), 'cx') ?? NaN)).toBeCloseTo(0.6, 5)
    await page.getByRole('button', { name: /^Undo \(/ }).first().click({ timeout: 8000 })
    await until(labels, [], 12)
    await page.getByRole('button', { name: /^Redo \(/ }).first().click({ timeout: 8000 })
    await until(labels, expected, 12)
  } finally { await site.close() }
}, 90_000)
