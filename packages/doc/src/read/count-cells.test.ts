import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('W08 counts a stable paragraph range ending inside a table and excludes a trailing note [cap:DO-07]', () => {
  const file = documents.create('Table range', { context: shelfContext })
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Skip blue' }, { table: { content: [['red', 'green apple']], headingRows: 0, totalRow: false } }] },
    { edit: 'addFootnote', at: 'paragraph 1', offset: 9, text: 'An extra note' },
  ]))
  const id = done(file.read({ what: 'object', place: 'paragraph 1' })).objects?.[0]?.id
  if (id === undefined) throw new Error('Missing body paragraph')
  done(file.edit([{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'New title' }] }]))
  const doc = openSnapshot(done(file.save()))
  const boundaries = { words: new Intl.Segmenter('en', { granularity: 'word' }), characters: new Intl.Segmenter('en', { granularity: 'grapheme' }) }
  const from = { at: id, offset: 5 }, to = { at: 'table 1 B1', offset: 5 }
  const ask = { what: 'statistics', role: 'owner', boundaries, query: { scope: 'selection', from, to } } as const
  expect(read(doc, ask)).toEqual({ marks: new Map(), statistics: { words: 3, characters: 12, withoutSpaces: 12 } })
  expect(read(doc, { ...ask, query: { ...ask.query, to: { at: 'footnote 1', offset: 3 } } })).toHaveProperty('refused', 'invalid')
})
