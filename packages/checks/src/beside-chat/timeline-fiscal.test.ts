import { readDeck, shapesOn, timelineOf } from '@office/deck'
import { at, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 keeps the selected fiscal start across scale changes and exports ending-year headings [cap:TC15]', async () => {
  const announced = Object.fromEntries(['addSlide', 'addShape'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Fiscal', in: shared }))
    await overHttp(auth, site.address).caller.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('button', { name: 'Chart', exact: true }).first().click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('timeline', { timeout: 8000 })
    await dialog.getByLabel('Group name').fill('Plan')
    const scale = dialog.getByLabel('Calendar scale'), month = dialog.getByLabel('Fiscal year starts')
    expect(await month.count()).toBe(0)
    await scale.selectOption('quarter')
    expect(await month.count()).toBe(1)
    expect(await month.inputValue()).toBe('')
    await month.selectOption({ label: 'July' })
    await scale.selectOption('month')
    expect(await month.count()).toBe(0)
    await scale.selectOption('year')
    expect(await month.inputValue()).toBe('7')
    await dialog.getByLabel('Window end').fill('2028-09-30')
    await dialog.getByRole('button', { name: 'Add', exact: true }).click({ timeout: 5000 })
    const saved = async () => {
      const { deck } = readDeck(await given(boss, id), 'Plan')
      const shapes = shapesOn(deck.tree(deck.slides[0]?.path ?? '')), group = shapes.find((s) => s.name === 'Plan')
      return [group === undefined ? undefined : timelineOf(group.element)?.fiscalStartMonth, ...shapes.filter((s) => s.name.startsWith('Plan / period ')).map((s) => textOf(at(s.element, 'p:txBody')))]
    }
    await until(saved, [7, 'FY 2028', 'FY 2029'], 12)
  } finally { await site.close() }
}, 90_000)
