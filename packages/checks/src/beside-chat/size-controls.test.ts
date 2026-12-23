import { readDeck } from '@office/deck'
import { readPlacement } from '@office/draw'
import { at } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D08 changes all slides to portrait using fit, undoes, then crops and reopens the presentation [cap:SL-02] [cap:CMD-DECK-SET-SLIDE-SIZE]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'setSlideSize'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Canvas', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 90, y: 60, width: 180, height: 120 } },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const canvas = async () => {
      const deck = readDeck(await given(boss, id)).deck
      const box = readPlacement(
        at(deck.tree(deck.slides[0]?.path ?? ''), 'p:cSld', 'p:spTree', 'p:sp', 'p:spPr', 'a:xfrm'),
      )
      return [deck.size.width, deck.size.height, box.x, box.y, box.width, box.height]
    }
    const thumbnails = async (portrait: boolean) => {
      const pictures = page.getByRole('listbox', { name: 'Slides' }).locator('canvas')
      const a = await pictures.nth(0).boundingBox(),
        b = await pictures.nth(1).boundingBox()
      if (a === null || b === null) throw new Error('Missing slide thumbnail')
      expect(a.height > a.width).toBe(portrait)
      expect(b.height).toBe(a.height)
      expect(b.y).toBeGreaterThanOrEqual(a.y + a.height)
    }
    const format = page.getByRole('button', { name: /^Format \(/ }).first()
    await format.click({ timeout: 8000 })
    const width = page.getByLabel('Slide width (pt)', { exact: true })
    const height = page.getByLabel('Slide height (pt)', { exact: true })
    const orientation = page.getByRole('combobox', { name: 'Orientation', exact: true })
    const policy = page.getByRole('combobox', { name: 'Resize content', exact: true })
    const apply = page.getByRole('button', { name: 'Resize all slides', exact: true })
    await width.waitFor({ timeout: 8000 })
    expect(await width.inputValue()).toBe('960')
    expect(await height.inputValue()).toBe('540')
    await thumbnails(false)
    await orientation.selectOption('portrait')
    expect(await width.inputValue()).toBe('540')
    expect(await height.inputValue()).toBe('960')
    await width.fill('0')
    expect(await apply.isDisabled()).toBe(true)
    await width.fill('480')
    await height.fill('720')
    expect(await policy.inputValue()).toBe('fit')
    await apply.click()
    await until(canvas, [480, 720, 45, 255, 90, 60], 12)
    await thumbnails(true)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(canvas, [960, 540, 90, 60, 180, 120], 12)
    await thumbnails(false)
    await width.fill('480')
    await height.fill('720')
    await policy.selectOption('crop')
    await apply.click()
    await until(canvas, [480, 720, -280, 80, 240, 160], 12)
    await thumbnails(true)
    await page.reload()
    await format.click({ timeout: 8000 })
    expect(await width.inputValue()).toBe('480')
    expect(await height.inputValue()).toBe('720')
    expect(await orientation.inputValue()).toBe('portrait')
    expect(await canvas()).toEqual([480, 720, -280, 80, 240, 160])
  } finally {
    await site.close()
  }
}, 120_000)
