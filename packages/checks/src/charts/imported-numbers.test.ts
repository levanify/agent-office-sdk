import { readDeck, saveSnapshot } from '@office/deck'
import { checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, idsAndNames, reopened, TryDeck } from '../decks/try-deck.ts'

it('D08 respects the imported slide root number when adding a grouped timeline [cap:TC15]', () => {
  const blank = new TryDeck()
  blank.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  const bytes = asFile(blank.deck)
  const start = '2028-01-01', end = '2028-01-03'
  const add = (input: Uint8Array) => {
    const file = new TryDeck(saveSnapshot(readDeck(input, 'client').deck), { names: 'author' })
    file.does({
      edit: 'addShape', slide: 'Slide 1', kind: 'timeline', name: 'Delivery',
      position: { x: 30, y: 40, width: 410, height: 200 },
      timeline: { start, end, scale: 'day', rows: [{ id: 'r', label: 'Build', items: [{ kind: 'bar', id: 'a', label: 'Work', start, end }] }] },
    })
    return file.deck
  }
  const numbers = (deck: ReturnType<typeof add>) => {
    const tree = deck.tree(deck.slides[0]?.path ?? '')
    if (tree === undefined) throw new Error('Missing slide')
    return [...everyElement(tree)].filter((node) => node.name === 'p:cNvPr').map((node) => node.attributes['id'])
  }
  const original = add(bytes), occupied = numbers(original)[1]
  if (occupied === undefined) throw new Error('Missing group')
  const input = changedFile(bytes, (path, text) => path === original.slides[0]?.path ? text.replace(/(<p:cNvPr\b[^>]*\bid=")\d+"/, '$1' + occupied + '"') : text)
  const deck = add(input), ids = numbers(deck)
  expect(ids[0]).toBe(occupied)
  expect(new Set(ids).size).toBe(ids.length)
  expect(checkPackage(OfficePackage.open(asFile(deck)))).toEqual([])
  expect(numbers(reopened(deck))).toEqual(ids)
  expect(idsAndNames(reopened(deck))).toEqual(idsAndNames(deck))
})
