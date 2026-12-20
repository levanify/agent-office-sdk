import { decks } from '@office/deck'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const host = { context: shelfContext }
it('U01 sends a workbook revision before a nested undo and redo [cap:SDK-LOCAL-EVENTS]', () => {
  const book = workbooks.create('Nested', host), seen: string[] = []
  book.onChange(({ kind }) => {
    if (kind === 'edit') book.undo()
    if (kind === 'undo') book.redo()
  })
  book.onChange(({ kind, revision }) => { seen.push(kind + ' ' + String(revision)) })
  expect(book.undo()).toHaveProperty('refused', 'invalid')
  expect(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[7]] }])).toMatchObject({ revision: 1 })
  expect(seen).toEqual(['edit 1', 'undo 2', 'redo 3'])
  expect(book.revision).toBe(3)
})

it('U01 finishes delivering a document edit before disposal [cap:SDK-LOCAL-EVENTS]', () => {
  const doc = documents.create('Close', host), seen: string[] = []
  doc.onChange(() => { doc.dispose() })
  doc.onChange(({ kind }) => { seen.push(kind) })
  doc.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Saved' }] }])
  doc.dispose()
  expect(doc.undo()).toHaveProperty('refused', 'deleted')
  expect(seen).toEqual(['edit', 'disposed'])
})

it('U01 snapshots deck subscriptions at each commit and keeps other sessions independent [cap:SDK-LOCAL-EVENTS]', () => {
  const deck = decks.create('Original', host), seen: number[] = [], other = decks.create('Independent', host)
  const slide = { edit: 'addSlide', layout: 'Title Only', title: 'Results', where: 'end' } as const
  deck.onChange(({ kind }) => {
    if (kind === 'edit') {
      deck.undo()
      stop()
      deck.redo()
    }
  })
  const stop = deck.onChange(({ revision }) => { seen.push(revision) })
  other.edit([slide])
  deck.edit([slide])
  deck.dispose()
  expect(seen).toEqual([1, 2])
})
