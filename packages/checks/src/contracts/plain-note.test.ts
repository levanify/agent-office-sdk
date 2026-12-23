import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { accepted, manyNotes, movedNotes, noteHost, reopenedNotes } from './plain-note.ts'

it('S26 separates relocated Excel notes from a discussion after full and clean workbook round trips [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', () => {
  const { original, moved, full, clean } = movedNotes()
  expect(original).toBeTruthy()
  expect(moved).toBe(original)
  expect(reopenedNotes(full)).toEqual({
    cells: [
      ['B7', null, null],
      ['C7', null, null],
      ['B8', null, 'Awaiting filing'],
      ['C8', 42, 'Tax included'],
      ['D8', 8, null],
      ['E8', 5, null],
    ],
    discussion: 'in_the_way',
  })
  expect(reopenedNotes(clean)).toEqual({
    cells: [
      ['B7', null, null],
      ['C7', null, null],
      ['B8', null, null],
      ['C8', 42, null],
      ['D8', 8, null],
      ['E8', 5, null],
    ],
    discussion: 'available',
  })
})

it('S26 refuses conflicting copies and stale note retries without touching the value or undo history [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', () => {
  const cell = 'Sheet1!B4',
    other = 'Sheet1!C4'
  const book = workbooks.create('Pricing', noteHost())
  try {
    accepted(
      book.edit([
        { edit: 'setCells', at: cell, values: [[9, 3]] },
        { edit: 'addComment', at: other, text: 'Breakdown?' },
      ]),
    )
    const text = 'x'.repeat(32000)
    const add = { edit: 'setNote', cell, text } as const
    const read = () => accepted(book.objects(cell)).objects[0]?.cell
    expect(accepted(book.editAt(1, [add])).revision).toBe(2)
    const before = accepted(book.save())
    expect(book.editAt(1, [add])).toHaveProperty('refused', 'changed_since')
    expect(book.edit([{ edit: 'copyCells', from: cell, to: other, what: 'everything' }])).toHaveProperty(
      'refused',
      'in_the_way',
    )
    expect(book.edit([{ ...add, cell: other }])).toHaveProperty('refused', 'in_the_way')
    expect(book.edit([{ edit: 'addComment', at: cell, text: 'Why?' }])).toHaveProperty('refused', 'in_the_way')
    for (const edit of [
      { ...add, cell: 'Sheet1!B4:B6' },
      { ...add, text: '' },
      { ...add, text: text + 'x' },
    ]) {
      expect(book.edit([edit])).toHaveProperty('refused', 'invalid')
    }
    expect(book.revision).toBe(2)
    expect(book.save()).toEqual(before)
    expect(read()).toMatchObject({ value: 9, note: text })
    expect(accepted(book.undo()).revision).toBe(3)
    expect(read()).not.toHaveProperty('note')
    expect(accepted(book.redo()).revision).toBe(4)
    expect(read()).toMatchObject({ value: 9, note: text })
    expect(accepted(book.editAt(4, [{ ...add, text: null }])).revision).toBe(5)
    expect(read()).toHaveProperty('value', 9)
    expect(read()).not.toHaveProperty('note')
    accepted(book.undo())
    expect(read()).toMatchObject({ value: 9, note: text })
    accepted(book.redo())
    expect(read()).not.toHaveProperty('note')
  } finally {
    book.dispose()
  }
})

it('S26 reads 1,481 distinct plain notes after copying and reopening with 500 objects per page [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', () => {
  expect(manyNotes()).toEqual({ count: 1481, pages: [500, 500, 481], over: 'invalid' })
}, 120_000)
