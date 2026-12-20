import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const host = { context: shelfContext }
function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const set = (value: number) => ({ edit: 'setCells' as const, at: 'Sheet1!A1', values: [[value]] })

it('U01 T16 rejects 1,001 edits before reading host state and accepts 1,000 together [cap:SDK-LOCAL-BATCH]', () => {
  let calls = 0
  const book = workbooks.create('Boundary', { context: () => { calls++; return shelfContext() } })
  const batch = Array.from({ length: 1_000 }, (_, i) => set(i)), before = calls
  expect(book.edit([...batch, set(1_000)])).toHaveProperty('refused', 'invalid')
  expect(book.edit([])).toHaveProperty('refused', 'invalid')
  expect([book.revision, calls]).toEqual([0, before])
  expect(book.edit(batch)).toMatchObject({ revision: 1 })
  expect(accepted(accepted(book.range('Sheet1!A1')).read()).cells).toMatchObject([[{ value: 999 }]])
  expect(book.undo()).toMatchObject({ revision: 2 })
  expect(book.undo()).toHaveProperty('refused', 'invalid')
})

it('U01 T16 a stale local batch never replaces an intervening revision or its redo [cap:SDK-LOCAL-BATCH]', () => {
  const book = workbooks.create('Bound', host), seen: number[] = []
  book.onChange(({ revision }) => { seen.push(revision) })
  expect(book.editAt(0, [set(7)])).toMatchObject({ revision: 1 })
  expect(book.editAt(0, [set(7)])).toHaveProperty('refused', 'changed_since')
  expect(book.editAt(1, [set(9), { edit: 'setCells', at: 'Missing!A1', values: [[2]] }])).toHaveProperty('refused')
  const copy = workbooks.open(accepted(book.save()), host)
  expect(accepted(accepted(copy.range('Sheet1!A1')).read()).cells).toMatchObject([[{ value: 7 }]])
  accepted(book.undo())
  expect(book.editAt(1, [set(8)])).toHaveProperty('refused', 'changed_since')
  accepted(book.redo())
  expect(book.editAt(2, [set(9)])).toHaveProperty('refused', 'changed_since')
  expect(seen).toEqual([1, 2, 3])
})

it('U01 W07 D01 limits document and slide writes to a valid open revision [cap:SDK-LOCAL-BATCH]', () => {
  const doc = documents.create('Draft', host), deck = decks.create('Slides', host)
  const text = [{ edit: 'insertBlocks' as const, where: 'end' as const, blocks: [{ paragraph: 'Hello' }] }]
  const slide = [{ edit: 'addSlide', layout: 'Title Only', title: 'Update', where: 'end' }] as const
  for (const version of [0.5, -1, Number.NaN, Number.MAX_SAFE_INTEGER + 1]) {
    expect(doc.editAt(version, text)).toHaveProperty('refused', 'invalid')
    expect(deck.editAt(version, slide)).toHaveProperty('refused', 'invalid')
  }
  expect(doc.editAt(0, text)).toMatchObject({ revision: 1 })
  expect(deck.editAt(0, slide)).toMatchObject({ revision: 1 })
  expect(doc.editAt(0, text)).toHaveProperty('refused', 'changed_since')
  expect(deck.editAt(0, slide)).toHaveProperty('refused', 'changed_since')
  doc.dispose()
  deck.dispose()
  expect(doc.editAt(1, text)).toHaveProperty('refused', 'deleted')
  expect(deck.editAt(1, slide)).toHaveProperty('refused', 'deleted')
})
