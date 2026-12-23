import { notesOf, readDeck } from '@office/deck'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D06 creates, duplicates, reorders and restores slides from the thumbnail strip [cap:SL-01] [cap:CMD-DECK-ADD-SLIDE] [cap:CMD-DECK-DUPLICATE-SLIDE] [cap:CMD-DECK-MOVE-SLIDES] [cap:CMD-DECK-DELETE-SLIDES]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'duplicateSlide', 'moveSlides', 'deleteSlides'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Order', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'First', notes: 'Speak first' },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const strip = page.getByRole('listbox', { name: 'Slides' })
    const row = (index: number) => strip.getByRole('option', { name: 'Slide ' + index, exact: true })
    const order = async () => {
      const deck = readDeck(await given(boss, id)).deck
      return deck.slides.map((slide) => notesOf(deck, slide.path))
    }
    await row(1).click({ timeout: 8000 })
    await strip.press('Enter')
    await until(order, ['Speak first', ''])
    await row(1).click()
    await strip.press('ControlOrMeta+d')
    await until(order, ['Speak first', 'Speak first', ''])
    await row(2).click()
    await strip.press('Alt+ArrowDown')
    await until(order, ['Speak first', '', 'Speak first'])
    await row(1).click()
    await strip.press('Delete')
    await until(order, ['', 'Speak first'])
    await strip.press('ControlOrMeta+z')
    await until(order, ['Speak first', '', 'Speak first'])
    await page.reload()
    await row(3).waitFor({ timeout: 8000 })
    expect(await strip.getByRole('option').count()).toBe(3)
    expect(await order()).toEqual(['Speak first', '', 'Speak first'])
  } finally {
    await site.close()
  }
}, 120_000)
