import { OpenArtifact } from '@office/core'
import type { Stretch } from '@office/draw/editor'
import { describe, expect, it } from 'vitest'
import { doc } from '../public.ts'
import type { Doc, DocReader } from '../model/doc.ts'
import { ParagraphOrder } from './paragraph-order.ts'
import { parted, replaced, spotAfter, textIn, type Made } from './stretch-edits.ts'

let count = 0
const context = { ids: { next: () => `t${(++count).toString(36).padStart(5, '0')}` }, author: 'u_one', authorName: 'One', now: '2026-12-19T00:00:00.000Z', linked: () => undefined, upload: () => undefined }
function opened(blocks: readonly Readonly<Record<string, unknown>>[]): OpenArtifact<DocReader, Doc> {
  const file = new OpenArtifact(doc, doc.empty('Test')), made = file.request([{ edit: 'insertBlocks', where: 'start', blocks }], context, { now: context.now, fresh: 'no' })
  if ('refusal' in made) throw new Error(made.refusal.message)
  return file
}
function go(file: OpenArtifact<DocReader, Doc>, make: (reader: DocReader, at: (paragraph: number, offset: number) => Stretch['from']) => Made): { readonly texts: readonly string[]; readonly caret: readonly [number, number] } {
  const order = new ParagraphOrder(), { reader } = file, { ids } = order.body(reader), made = make(reader, (paragraph, offset) => ({ block: ids[paragraph] ?? '', at: offset }))
  if (made.edits.length > 0) { const done = file.request(made.edits, context, { now: context.now, fresh: 'no' }); if ('refusal' in done) throw new Error(done.refusal.message) }
  const flow = order.body(file.reader), spot = spotAfter(file.reader, flow, made.after)
  return { texts: flow.ids.map((id) => textIn(file.reader, id)), caret: [flow.at.get(spot.block) ?? -1, spot.at] }
}
const flow = (reader: DocReader): ReturnType<ParagraphOrder['body']> => new ParagraphOrder().body(reader)
const three = [{ paragraph: 'One plum' }, { paragraph: 'Two pears' }, { paragraph: 'Three figs' }]

describe('typing over a choice', () => {
  it('W08 types over words in one paragraph and leaves the caret behind them', () => {
    const { texts, caret } = go(opened(three), (d, at) => replaced(d, flow(d), { from: at(0, 4), to: at(0, 8) }, 'fig'))
    expect(texts.slice(0, 3)).toEqual(['One fig', 'Two pears', 'Three figs'])
    expect(caret).toEqual([0, 7])
  })
  it('W08 types over the end of one paragraph, all of the next and the start of a third', () => {
    const { texts, caret } = go(opened(three), (d, at) => replaced(d, flow(d), { from: at(0, 4), to: at(2, 6) }, 'and '))
    expect(texts.slice(0, 1)).toEqual(['One and figs'])
    expect(caret).toEqual([0, 8])
  })
  it('W08 pastes several lines over several paragraphs', () => {
    const { texts, caret } = go(opened(three), (d, at) => replaced(d, flow(d), { from: at(0, 4), to: at(2, 6) }, 'a\nb\nc '))
    expect(texts.slice(0, 3)).toEqual(['One a', 'b', 'c figs'])
    expect(caret).toEqual([2, 2])
  })
  it('W01 keeps the look of the paragraph that stays when a whole one before it goes', () => {
    const file = opened([{ paragraph: 'Title', named: 'Heading 1' }, { paragraph: 'Body' }]), { texts, caret } = go(file, (d, at) => replaced(d, flow(d), { from: at(0, 0), to: at(1, 0) }, ''))
    expect(texts[0]).toBe('Body')
    expect(caret).toEqual([0, 0])
    const [first] = file.reader.blocks
    expect(first === undefined ? 0 : file.reader.formatting.paragraph(first.element).outline).toBeUndefined()
  })
  it('W03 empties the cells and deletes the paragraphs between when a choice ends inside a table', () => {
    const file = opened([{ paragraph: 'Before' }, { paragraph: 'Middle' }, { table: { content: [['a', 'b'], ['c', 'd']] } }, { paragraph: 'After' }])
    const { texts, caret } = go(file, (d, at) => replaced(d, flow(d), { from: at(0, 3), to: at(3, 1) }, ''))
    expect(texts.slice(0, 5)).toEqual(['Bef', '', '', 'c', 'd'])
    expect(caret).toEqual([0, 3])
  })
  it('W03 deletes a whole table that lies between two chosen paragraphs', () => {
    const { texts } = go(opened([{ paragraph: 'Before' }, { table: { content: [['a', 'b']] } }, { paragraph: 'After' }]), (d, at) => replaced(d, flow(d), { from: at(0, 3), to: at(3, 2) }, 'X'))
    expect(texts[0]).toBe('BefXter')
  })
  it('W01 begins a new paragraph in the middle, at the start and over a choice', () => {
    expect(go(opened(three), (d, at) => parted(d, flow(d), { from: at(0, 4), to: at(0, 4) }))).toMatchObject({ caret: [1, 0] })
    expect(go(opened(three), (d, at) => parted(d, flow(d), { from: at(0, 0), to: at(0, 0) })).texts.slice(0, 2)).toEqual(['', 'One plum'])
    const over = go(opened(three), (d, at) => parted(d, flow(d), { from: at(0, 3), to: at(1, 3) }))
    expect(over.texts.slice(0, 2)).toEqual(['One', ' pears'])
    expect(over.caret).toEqual([1, 0])
  })
})
