import { notesOf, readDeck, shapesOn } from '@office/deck'
import { textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D07 reviews only the current slide, ignores one spelling and applies selected UK spelling and repetition fixes [cap:SL-15] [cap:CMD-DECK-APPLY-PROOFING]', async () => {
  const announced = Object.fromEntries(['addSlide', 'applyProofing'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Proofing', in: shared }))
    await boss.edit(id, [
      {
        edit: 'addSlide',
        layout: 'Title Only',
        where: 'end',
        title: 'Teh color of of paper',
        notes: 'I recieve a sheet.',
      },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'I recieve no paper' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const snapshot = async () => {
      const { deck } = readDeck(await given(boss, id))
      return deck.slides.map((s) => [textOf(shapesOn(deck.tree(s.path))[0]?.element), notesOf(deck, s.path)])
    }
    const initial = [
      ['Teh color of of paper', 'I recieve a sheet.'],
      ['I recieve no paper', ''],
    ]
    const changed = [['Teh colour of paper', 'I recieve a sheet.'], initial[1]]
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const tick = (name: string) => page.getByRole('checkbox', { name, exact: true })
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    await page.keyboard.press('ControlOrMeta+f')
    await page.getByRole('combobox', { name: 'Proofing language' }).selectOption('en-GB', { timeout: 6000 })
    await page.getByRole('combobox', { name: 'Review text in' }).selectOption('slide')
    await button('Review spelling').click()
    expect(await tick('recieve → receive').count()).toBe(0)
    expect(await tick('Teh → The').count()).toBe(1)
    await tick('Teh → The').check()
    await button('Ignore').first().click()
    expect(await button('Apply selected corrections').isDisabled()).toBe(true)
    await tick('color → colour').check()
    await tick('Remove repeated “of”').check()
    await button('Apply selected corrections').click()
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
