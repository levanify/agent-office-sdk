import { readDeck, shapesOn } from '@office/deck'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D12 pastes anchored timeline guides and previews a window without discarding hidden brackets [cap:TC15]', async () => {
  const announced = Object.fromEntries(['addSlide', 'addShape'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Plan', in: shared }))
    await overHttp(auth, site.address).caller.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('button', { name: 'Chart', exact: true }).first().click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Add a chart' })
    await dialog.getByLabel('Kind').selectOption('timeline', { timeout: 8000 })
    await dialog.getByLabel('Group name').fill('Phases')
    const field = dialog.getByLabel('Calendar guides'), add = dialog.getByRole('button', { name: 'Add', exact: true })
    expect(await field.count()).toBe(1)
    await field.fill('m,line,@gone')
    expect(await add.isDisabled()).toBe(true)
    await field.fill('s,shade,2028-02-10,2028-02-01')
    expect(await add.isDisabled()).toBe(true)
    const rows = 'm,line,@launch\ns,shade,2028-02-07,@launch\np,bracket,2028-02-01,@launch,Prep'
    await field.fill(rows)
    expect(await dialog.getByRole('status').textContent()).toContain('3 guides')
    const end = dialog.getByLabel('Window end')
    await end.fill('2028-01-31')
    expect(await dialog.getByRole('status').textContent()).toContain('0 guides')
    await end.fill('2028-03-31')
    expect(await field.inputValue()).toBe(rows)
    await add.click({ timeout: 5000 })
    const names = async () => {
      const { deck } = readDeck(await given(boss, id), 'Plan')
      return shapesOn(deck.tree(deck.slides[0]?.path ?? '')).map((s) => s.name)
    }
    await until(names, expect.arrayContaining(['Phases / bracket p', 'Phases / bracket p start', 'Phases / bracket p end', 'Phases / line m', 'Phases / shade s']), 12)
  } finally { await site.close() }
}, 90_000)
