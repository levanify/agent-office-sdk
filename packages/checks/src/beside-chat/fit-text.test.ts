import { readDeck, shapesOn } from '@office/deck'
import { at, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D08 switches from warnings to constrained shrink and then grows the shape to show every line [cap:SL-17] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'setShapeStyle', 'setText', 'setParagraphStyle'].map((name) => [
      'edit deck ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Text fit', in: shared }))
    const text = 'Top\nMiddle\nLast'
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'Forecast',
        text,
        textStyle: { size: 24 },
        look: { textBox: { fit: 'none', anchor: 'top' } },
        position: { x: 200, y: 100, width: 200, height: 26 },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const snapshot = async () => {
      const { deck } = readDeck(await given(boss, id))
      const shape = shapesOn(deck.tree(deck.slides[0]?.path ?? ''))[0]?.element
      const body = at(shape, 'p:txBody', 'a:bodyPr')
      return [textOf(shape), at(body, 'a:normAutofit')?.attributes['fontScale'], at(body, 'a:spAutoFit') !== undefined]
    }
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    await page.keyboard.press('Tab')
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click()

    const choose = page.getByRole('combobox', { name: 'When it does not fit' })
    await choose.selectOption('shrink', { timeout: 5500 })
    const minimum = page.getByRole('textbox', { name: 'Minimum font size' })
    await minimum.fill('12', { timeout: 5500 })
    await minimum.press('Enter')
    const actual = ['TopMiddleLast', '50000', false]
    await until(snapshot, actual, 12)
    const status = page.getByRole('status', { name: 'Text fitting' })
    expect(await status.textContent()).toContain('Middle')
    await choose.selectOption('grow')
    await until(snapshot, ['TopMiddleLast', undefined, true], 10)
    expect(await status.textContent()).toContain('fits')
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(snapshot, actual, 10)
    expect(await minimum.inputValue()).toBe('12')
    await page.reload()
    await page.getByRole('list', { name: 'On this slide' }).waitFor()
    expect(await snapshot()).toEqual(actual)
  } finally {
    await site.close()
  }
}, 120000)
