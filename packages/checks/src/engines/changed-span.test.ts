import { valueAt } from '@office/deck'
import { expect, it } from 'vitest'
import { TryDeck } from '../decks/try-deck.ts'

const table = 'Slide 1/Table 1'
const span = { edit: 'mergeTableCells', table, cells: 'A1:B2', merge: true } as const
function merged() {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank' },
    {
      edit: 'addTable',
      slide: 'Slide 1',
      position: { x: 40, y: 80, width: 360 },
      content: [
        ['A', 'B'],
        ['C', 'D'],
        ['E', 'F'],
      ],
    },
    span,
  )
  return file
}
const value = (file: TryDeck, cell: string) => valueAt(file.deck, table + '/' + cell)?.shown[0]?.[0]
it('D09 does not distribute merged text to newly inserted row and column IDs after the span returns to its old size [cap:SL-30] [cap:SL-29]', () => {
  for (const axis of ['row', 'column']) {
    const file = merged()
    if (axis === 'row')
      file.does({ edit: 'insertTableRows', table, before: 2, count: 1 }, { edit: 'deleteTableRows', table, rows: [3] })
    else
      file.does(
        { edit: 'insertTableColumns', table, before: 2, count: 1 },
        { edit: 'deleteTableColumns', table, columns: [3] },
      )
    file.does({ ...span, merge: false })
    expect(value(file, 'A1')).toBe('A\nB\nC\nD')
    expect(value(file, 'B2')).toBe('')
  }
  const shifted = merged()
  shifted.does({ edit: 'insertTableRows', table, before: 1, count: 1 }, { ...span, cells: 'A2', merge: false })
  expect(value(shifted, 'A2')).toBe('A')
  expect(value(shifted, 'B3')).toBe('D')
})
