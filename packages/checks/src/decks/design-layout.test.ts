import { isRefusal } from '@office/core'
import { layoutsOf, readDeck, saveSnapshot } from '@office/deck'
import { at, checkPackage, child, elementsOf, OfficePackage, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

function placeholders(tree: Element | undefined) {
  const shapes = at(tree, 'p:cSld', 'p:spTree')
  if (shapes === undefined) throw Error('Missing design shapes')
  return elementsOf(shapes).flatMap((shape) => {
    const ph = at(shape, 'p:nvSpPr', 'p:nvPr', 'p:ph')
    const properties = at(shape, 'p:nvSpPr', 'p:cNvPr')
    if (ph === undefined || properties === undefined) return []
    return [
      {
        id: Number(properties.attributes['id']),
        type: ph.attributes['type'] ?? 'obj',
        index: ph.attributes['idx'],
        offset: child(at(shape, 'p:spPr', 'a:xfrm'), 'a:off')?.attributes,
      },
    ]
  })
}
it('D03 creates a master and a sibling layout from two imported designs while keeping their other placeholders [cap:SL-06] [cap:CMD-DECK-SET-DESIGN-LAYOUT]', () => {
  const base = new TryDeck()
  base.does({ edit: 'addSlide', layout: 'Title Only', title: 'Existing', where: 'end' })
  const bytes = changedFile(asFile(base.deck), (path, text) =>
    path.startsWith('ppt/slideLayouts/')
      ? text
          .replace('name="Title Only"', 'name="Imported cover"')
          .replace('name="Title and Content"', 'name="Imported body"')
      : text,
  )
  const file = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  const original = layoutsOf(file.deck)
  const cover = original.find((l) => l.name === 'Imported cover'),
    body = original.find((l) => l.name === 'Imported body')
  if (cover === undefined || body === undefined) throw Error('Missing imported designs')
  const master = placeholders(file.deck.tree(cover.master))
  const shared = placeholders(file.deck.tree(body.path))
  expect(master.length).toBeGreaterThan(1)
  const made = file.tries({ edit: 'setDesignLayout', action: 'createMaster', layout: cover.name, name: 'Editorial' })
  expect(made).not.toHaveProperty('refused')
  if (isRefusal(made)) throw Error(made.message)
  const sibling = file.does({
    edit: 'setDesignLayout',
    action: 'createLayout',
    layout: body.name,
    name: 'Overview',
    placeholders: [{ add: 'body', position: { x: 12, y: 80, width: 400, height: 300 } }],
  })
  const slides = file.does(
    { edit: 'addSlide', layout: 'Editorial', where: 'end', title: 'Review' },
    { edit: 'addSlide', layout: 'Overview', where: 'end', title: 'Recommendations', texts: ['One', 'Two'] },
  )
  const saved = asFile(file.deck)
  expect(checkPackage(OfficePackage.open(saved))).toEqual([])
  const deck = readDeck(saved).deck
  const designs = layoutsOf(deck)
  expect(designs.length).toBe(original.length + 2)
  const editorial = designs.find((l) => l.name === 'Editorial'),
    summary = designs.find((l) => l.name === 'Overview')
  if (!editorial || !summary) throw Error('Missing authored designs')
  expect(editorial.master).not.toBe(cover.master)
  expect(deck.related(editorial.master, 'theme')).not.toBe(deck.related(cover.master, 'theme'))
  expect(summary.master).toBe(body.master)
  expect(placeholders(deck.tree(editorial.master))).toEqual(master)
  expect(placeholders(deck.tree(cover.master))).toEqual(master)
  expect(placeholders(deck.tree(body.path))).toEqual(shared)
  const added = placeholders(deck.tree(summary.path))
  expect(added.length).toBe(shared.length + 1)
  expect(added).toContainEqual(expect.objectContaining({ type: 'body', offset: { x: '152400', y: '1016000' } }))
  expect(new Set(added.map((item) => item.id)).size).toBe(added.length)
  expect(deck.slides.map((s) => deck.related(s.path, 'slideLayout'))).toEqual([
    cover.path,
    editorial.path,
    summary.path,
  ])
  file.shared.takeBack(slides)
  file.shared.takeBack(sibling)
  file.shared.takeBack(made)
  expect(layoutsOf(file.deck)).toEqual(original)
})
