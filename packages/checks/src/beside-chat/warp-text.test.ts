import { readDeck, shapesOn } from '@office/deck'
import { at, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D08 selects and replaces the middle of curved slide text and resets its path without moving the box [cap:SL-18] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'setShapeStyle', 'setText', 'setParagraphStyle'].map((name) => [
      'edit deck ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Path editing', in: shared }))
    const text = 'MMMMMMMMMM'
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'Direction',
        text,
        textStyle: { size: 24 },
        position: { x: 200, y: 100, width: 285, height: 180 },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const snapshot = async () => {
      const { deck } = readDeck(await given(boss, id))
      const shape = shapesOn(deck.tree(deck.slides[0]?.path ?? ''))[0]?.element
      return [
        textOf(shape),
        at(shape, 'p:txBody', 'a:bodyPr', 'a:prstTxWarp')?.attributes['prst'],
        at(shape, 'p:spPr', 'a:xfrm', 'a:ext')?.attributes['cx'],
      ]
    }
    const caret = page.locator('.ao-slide-writing .ao-caret')
    const point = async () => {
      const rect = await caret.boundingBox({ timeout: 5500 })
      if (!rect) throw Error('Missing caret')
      return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2, wide: rect.width > rect.height }
    }
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    await page.keyboard.press('Tab')
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click()
    const choose = page.getByRole('combobox', { name: 'Text path' })
    await choose.selectOption('up', { timeout: 5500 })
    await until(snapshot, [text, 'textCurveUp', '3619500'], 10)
    const depth = page.getByRole('textbox', { name: 'Path depth' })
    await depth.fill('12')
    await depth.press('Enter')
    await page.getByRole('textbox', { name: 'Direction', exact: true }).focus()
    await page.keyboard.press('F2')
    const end = await point()
    await page.keyboard.press('Home')
    await until(async () => (await point()).x < end.x, true, 5)
    const start = await point()
    for (let i = 0; i < 5; i++) {
      const from = await point()
      await page.keyboard.press('ArrowRight')
      await until(async () => (await point()).x > from.x, true, 5)
    }
    await until(async () => (await point()).x > start.x + 20, true, 5)
    const middle = await point()
    expect(middle.y).toBeLessThan(start.y - 3)
    await page.keyboard.press('End')
    await page.mouse.click(middle.x, middle.y)
    await page.keyboard.press('Shift+ArrowRight')
    await page.keyboard.type('X')
    const revised = 'MMMMMXMMMM'
    await until(snapshot, [revised, 'textCurveUp', '3619500'], 10)
    await page.keyboard.press('Escape')
    await choose.selectOption('none')
    await until(snapshot, [revised, 'textNoShape', '3619500'], 10)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(snapshot, [revised, 'textCurveUp', '3619500'], 10)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click()
    await until(snapshot, [revised, 'textNoShape', '3619500'], 10)
    await page.reload()
    await page.getByRole('list', { name: 'On this slide' }).waitFor()
    expect(await snapshot()).toEqual([revised, 'textNoShape', '3619500'])
  } finally {
    await site.close()
  }
}, 120000)
