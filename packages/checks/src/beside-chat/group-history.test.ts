import { notesOf, readDeck, shapesOn } from '@office/deck'
import { readPlacement } from '@office/draw'
import { at, checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D08 E08 moves a group and uses undo and redo after navigating between slides [cap:SL-04]', async () => {
  const announced = Object.fromEntries(
    ['addSlide', 'addShape', 'groupShapes', 'setPosition'].map((name) => ['edit deck ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Movement', in: shared }))
    await boss.edit(id, [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addSlide', layout: 'Title Only', title: 'Review', where: 'end', notes: 'Do not move' },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'rect',
        name: 'One',
        position: { x: 90, y: 60, width: 80, height: 60 },
      },
      {
        edit: 'addShape',
        slide: 'Slide 1',
        kind: 'ellipse',
        name: 'Two',
        position: { x: 210, y: 60, width: 70, height: 60 },
      },
      { edit: 'groupShapes', group: true, shapes: ['Slide 1/One', 'Slide 1/Two'] },
    ])
    const saved = async () => {
      const bytes = await given(boss, id)
      const deck = readDeck(bytes).deck
      const shapes = shapesOn(deck.tree(deck.slides[0]?.path ?? ''))
      const group = shapes.find((s) => s.kind === 'group')
      const box = readPlacement(at(group?.element, 'p:grpSpPr', 'a:xfrm'))
      const children = shapes
        .filter((s) => s.groups.length === 1)
        .map((s) => [s.name, readPlacement(at(s.element, 'p:spPr', 'a:xfrm')).x])
      return [
        box.x,
        box.y,
        box.width,
        children,
        notesOf(deck, deck.slides[1]?.path ?? ''),
        checkPackage(OfficePackage.open(bytes)),
      ]
    }
    const state = (left: number) => [
      left,
      60,
      190,
      [
        ['One', 90],
        ['Two', 210],
      ],
      'Do not move',
      [],
    ]
    expect(await saved()).toEqual(state(90))
    const { page } = await site.as(boss, '/files/' + id)
    const strip = page.getByRole('listbox', { name: 'Slides' })
    const row = (n: number) => strip.getByRole('option', { name: 'Slide ' + n, exact: true })
    await row(1).click({ timeout: 8000 })
    await strip.press('ArrowRight')
    await page.keyboard.press('Tab')
    await page.keyboard.press('Shift+ArrowRight')
    await until(saved, state(100), 12)
    await row(2).click()
    expect(await row(2).getAttribute('aria-selected')).toBe('true')
    await page
      .getByRole('button', { name: /^Undo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(saved, state(90), 12)
    await row(1).click()
    await row(2).click()
    await page
      .getByRole('button', { name: /^Redo \(/ })
      .first()
      .click({ timeout: 8000 })
    await until(saved, state(100), 12)
    await page.reload()
    await row(1).waitFor({ timeout: 8000 })
    expect(await saved()).toEqual(state(100))
  } finally {
    await site.close()
  }
}, 120000)
