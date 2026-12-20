import { isRefusal } from '@office/core'
import { checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, idsAndNames, reopened, TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

it('D08 keeps distinct native group and child identities across concurrent calendar and Mekko insertions [cap:TC15]', () => {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  const slide = 'Slide 1', start = '2028-01-01', end = '2028-01-03', position = { x: 30, y: 40, width: 410, height: 200 }
  const first = { edit: 'addShape', slide, kind: 'timeline', position, name: 'First', timeline: { start, end, scale: 'day', rows: [{ id: 'r', label: 'Build', items: [{ kind: 'bar', id: 'a', label: 'Work', start, end }] }] } }
  const right = { ...position, x: 480 }
  for (const second of [{ ...first, position: right, name: 'Second' }, { edit: 'addMekko', slide, position: right, mode: 'units', series: ['Base'], columns: [{ label: 'Region', width: 1, values: [3] }] }]) {
    const both = bothOrders(file.save(), [first], [second])
    if (isRefusal(both)) throw new Error(both.message)
    expect([both.clash, both.same]).toEqual([false, true])
    for (const deck of both.ended) {
      if (isRefusal(deck)) throw new Error(deck.message)
      const tree = deck.tree(deck.slides[0]?.path ?? '')
      if (tree === undefined) throw new Error('Missing slide')
      const numbers = [...everyElement(tree)].filter((e) => e.name === 'p:cNvPr').map((e) => e.attributes['id'])
      expect(new Set(numbers).size).toBe(numbers.length)
      expect(checkPackage(OfficePackage.open(asFile(deck)))).toEqual([])
      expect(idsAndNames(reopened(deck))).toEqual(idsAndNames(deck))
    }
  }
})
