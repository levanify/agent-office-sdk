import { readDeck } from '@office/deck'
import { at, numberAt } from '@office/ooxml'
import { expect, it } from 'vitest'
import { picture } from '../decks/try-deck.ts'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D03 shows a layout fill, applies a gradient and a picture, then resets and undoes the override [cap:SL-03] [cap:CMD-DECK-SET-BACKGROUND]', async () => {
  const announced = Object.fromEntries(['addSlide', 'setBackground'].map((name) => ['edit deck ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Colours', in: shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Title Slide', title: 'Start', where: 'end' }])
    const { page } = await site.as(boss, '/files/' + id)
    const format = page.getByRole('button', { name: /^Format \(/ }).first()
    const local = async () => {
      const deck = readDeck(await given(boss, id)).deck
      const fill = at(deck.tree(deck.slides[0]?.path ?? ''), 'p:cSld', 'p:bg', 'p:bgPr')
      if (at(fill, 'a:blipFill')) return 'picture'
      const gradient = at(fill, 'a:gradFill')
      return gradient === undefined ? 'inherited' : numberAt(at(gradient, 'a:lin'), 'ang')
    }
    await format.click({ timeout: 8000 })
    const apply = page.getByRole('button', { name: 'Apply gradient', exact: true })
    const status = page.getByLabel('Current background', { exact: true })
    await status.waitFor({ timeout: 8000 })
    expect(await status.textContent()).toContain('layout')
    await page.getByLabel('Gradient start', { exact: true }).fill('#123456')
    await page.getByLabel('Gradient end', { exact: true }).fill('#6699aa')
    const angle = page.getByLabel('Gradient angle', { exact: true })
    await angle.fill('361')
    expect(await apply.isDisabled()).toBe(true)
    await angle.fill('135')
    await apply.click()
    await until(local, 135 * 60000, 12)
    expect(await status.textContent()).toContain('gradient')
    await page
      .getByLabel('Picture as background', { exact: true })
      .setInputFiles({ name: 'Picture.png', mimeType: 'image/png', buffer: Buffer.from(picture) }, { timeout: 10000 })
    await until(local, 'picture', 15)
    expect(await status.textContent()).toContain('picture')
    await page.getByRole('button', { name: 'Use inherited background', exact: true }).click()
    await until(local, 'inherited', 12)
    expect(await status.textContent()).toContain('layout')
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(local, 'picture', 15)
    await page.reload()
    await format.click({ timeout: 8000 })
    await status.waitFor({ timeout: 8000 })
    expect(await status.textContent()).toContain('picture')
  } finally {
    await site.close()
  }
}, 120000)
