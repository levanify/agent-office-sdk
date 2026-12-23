import { notesOf, readDeck, shapesOn } from '@office/deck'
import { textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D07 finds speaker notes only when requested and replaces whole words on selected slides [cap:SL-14] [cap:CMD-DECK-REPLACE-TEXT]', async () => {
  const announced = Object.fromEntries(['addSlide', 'replaceText'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Deck search', in: shared }))
    await boss.edit(
      id,
      [1, 2, 3].map((number) => ({
        edit: 'addSlide',
        layout: 'Title Only',
        where: 'end',
        title: 'Open gate ' + number,
        notes: 'Open gate. Open gateway.',
      })),
    )
    const { page } = await site.as(boss, '/files/' + id)
    const snapshot = async () => {
      const { deck } = readDeck(await given(boss, id))
      return deck.slides.map((s) => [textOf(shapesOn(deck.tree(s.path))[0]?.element), notesOf(deck, s.path)])
    }
    const initial = [1, 2, 3].map((n) => ['Open gate ' + n, 'Open gate. Open gateway.'])
    const changed = [
      ['Close door 1', 'Close door. Open gateway.'],
      ['Close door 2', 'Close door. Open gateway.'],
      ['Open gate 3', 'Open gate. Open gateway.'],
    ]
    expect(await snapshot()).toEqual(initial)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const find = page.getByRole('textbox', { name: 'Find', exact: true })
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    await page.keyboard.press('ControlOrMeta+f')
    await find.waitFor({ timeout: 8000 })
    await find.fill('open gate')
    await page.getByRole('textbox', { name: 'Replace with' }).fill('Close door')
    await page.getByRole('checkbox', { name: 'Whole words only' }).check()
    await button('Find').click()
    await page.getByText('3 in 3 places', { exact: true }).waitFor({ timeout: 5000 })
    await page.getByRole('checkbox', { name: 'Include speaker notes' }).check()
    await button('Find').click()
    await page.getByText('6 in 6 places', { exact: true }).waitFor({ timeout: 5000 })
    await page.getByRole('option', { name: 'Slide 1', exact: true }).click()
    await page.getByRole('option', { name: 'Slide 2', exact: true }).click({ modifiers: ['Shift'] })
    await button('Replace on selected slides').click({ timeout: 6000 })
    await until(snapshot, changed, 10)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(snapshot, initial, 10)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click()
    await until(snapshot, changed, 10)
    await page.reload()
    await page.getByRole('list', { name: 'On this slide' }).waitFor()
    expect(await snapshot()).toEqual(changed)
  } finally {
    await site.close()
  }
}, 120000)
