import { readDeck, shapesOn } from '@office/deck'
import { at, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('D08 maps the rotated insertion caret and a pointer selection onto the same letters in a vertical mixed-direction shape [cap:SL-16] [cap:CMD-DECK-SET-SHAPE-STYLE]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'setShapeStyle', 'setText', 'setParagraphStyle'].map((name) => [
      'edit deck ' + name,
      '2026-12-20',
    ]),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Writing direction', in: shared }))
    const text = 'ABCD שלום'
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'Direction',
        text,
        textStyle: { size: 24 },
        position: { x: 200, y: 100, width: 200, height: 280, rotation: 21 },
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const snapshot = async () => {
      const { deck } = readDeck(await given(boss, id))
      const shape = shapesOn(deck.tree(deck.slides[0]?.path ?? ''))[0]?.element
      return [
        textOf(shape),
        at(shape, 'p:txBody', 'a:bodyPr')?.attributes['vert'],
        at(shape, 'p:spPr', 'a:xfrm')?.attributes['rot'],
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
    const choose = page.getByRole('combobox', { name: 'Writing mode' })
    await choose.selectOption('vertical', { timeout: 5500 })
    await until(snapshot, [text, 'vert', '1260000'], 10)
    await page.getByRole('textbox', { name: 'Direction', exact: true }).focus()
    await page.keyboard.press('F2')
    const writing = page.getByRole('textbox', { name: 'Text', exact: true })
    await writing.waitFor({ timeout: 5500 })
    const end = await point()
    await page.keyboard.press('Home')
    await until(async () => (await point()).y < end.y - 1, true, 5)
    const first = await point()
    expect(first.wide).toBe(true)
    await page.keyboard.press('ArrowRight')
    await until(async () => (await point()).y > first.y + 1, true, 5)
    const second = await point()
    expect(second.x).toBeLessThan(first.x)
    await page.keyboard.press('End')
    await page.mouse.click(second.x, second.y)
    await page.keyboard.press('Shift+ArrowRight')
    await page.keyboard.type('X')
    const revised = 'AXCD שלום'
    await until(snapshot, [revised, 'vert', '1260000'], 10)
    await page.keyboard.press('Escape')
    await choose.selectOption('vertical270')
    await until(snapshot, [revised, 'vert270', '1260000'], 10)
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click()
    await until(snapshot, [revised, 'vert', '1260000'], 10)
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click()
    await until(snapshot, [revised, 'vert270', '1260000'], 10)
    await page.reload()
    await page.getByRole('list', { name: 'On this slide' }).waitFor()
    expect(await snapshot()).toEqual([revised, 'vert270', '1260000'])
  } finally {
    await site.close()
  }
}, 120000)
