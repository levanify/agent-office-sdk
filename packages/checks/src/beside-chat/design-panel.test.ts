import { layoutsOf, readDeck } from '@office/deck'
import { at } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D03 creates a master, previews local overrides and applies an edited layout after renaming [cap:SL-06] [cap:CMD-DECK-SET-DESIGN-LAYOUT]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'setPosition', 'setDesignLayout'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Layout', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'First' },
      { edit: 'setPosition', shapes: ['Slide 1/Title 1'], x: 96 },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const press = async (name: string) => page.getByRole('button', { name, exact: true }).click({ timeout: 8000 })
    const combo = (name: string) => page.getByRole('combobox', { name, exact: true })
    const field = (name: string) => page.getByLabel(name, { exact: true })
    const read = async () => readDeck(await given(boss, id)).deck
    const assigned = async () => {
      const deck = await read()
      const path = deck.related(deck.slides[0]?.path ?? '', 'slideLayout')
      return layoutsOf(deck).find((l) => l.path === path)?.name
    }
    const open = async () => {
      await page
        .getByRole('button', { name: /^Format \(/ })
        .first()
        .click({ timeout: 8000 })
      await press('Edit slide designs')
    }
    await open()
    const action = combo('Design action')
    const layout = combo('Source layout')
    await action.selectOption('createMaster', { timeout: 8000 })
    await field('Design name').fill('Custom')
    await press('Create design')
    await until(async () => layoutsOf(await read()).some((item) => item.name === 'Custom'), true, 12)
    await layout.selectOption({ label: 'Custom / Custom' }, { timeout: 8000 })
    await action.selectOption('editLayout')
    await field('Design name').fill('Quarterly')
    await press('Rename design')
    await until(async () => layoutsOf(await read()).some((item) => item.name === 'Quarterly'), true, 12)
    await field('Placeholder x (pt)').fill('123')
    await press('Save placeholder position')
    await until(
      async () => {
        const deck = await read()
        const target = layoutsOf(deck).find((item) => item.name === 'Quarterly')
        return at(deck.tree(target?.path ?? ''), 'p:cSld', 'p:spTree', 'p:sp', 'p:spPr', 'a:xfrm', 'a:off')?.attributes[
          'x'
        ]
      },
      String(123 * 12700),
      12,
    )
    await action.selectOption('bind')
    expect(await field('Layout overrides').textContent()).toContain('1 local position')
    await press('Apply layout')
    await until(assigned, 'Quarterly', 12)
    const saved = await read()
    expect(
      at(saved.tree(saved.slides[0]?.path ?? ''), 'p:cSld', 'p:spTree', 'p:sp', 'p:spPr', 'a:xfrm', 'a:off')
        ?.attributes['x'],
    ).toBe(String(96 * 12700))
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(assigned, 'Title Only', 12)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(assigned, 'Quarterly', 12)
    await page.reload()
    await open()
    expect(await layout.locator('option:checked').textContent()).toBe('Custom / Quarterly')
  } finally {
    await site.close()
  }
}, 120000)
