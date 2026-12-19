import { isRefusal, OpenArtifact, type Context, type RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import type { Doc, DocReader } from '../model/doc.ts'
import { doc } from '../public.ts'
import { ParagraphOrder } from './paragraph-order.ts'
import { addTable, deleteBlocks, insertBlocks, setText, splitParagraph } from './raw-edits.ts'

let made = 0
const context: Context = { ids: { next: () => `h${(++made).toString(36).padStart(8, '0')}` }, author: 'u_me', authorName: 'Ada', now: '2026-12-19T00:00:00.000Z', linked: () => undefined, upload: () => undefined }
const changed = (file: OpenArtifact<DocReader, Doc>, ...edits: readonly RawEdit[]): void => { const done = file.request(edits, context, { now: context.now, fresh: 'no' }); if ('refusal' in done) throw new Error(isRefusal(done.refusal) ? done.refusal.message : 'refused') }
describe('the order of the paragraphs', () => {
  it('W08 stays the same object while words change, and is anew when paragraphs come or go', () => {
    const file = new OpenArtifact<DocReader, Doc>(doc, doc.empty('Plan')), order = new ParagraphOrder(), { reader } = file
    changed(file, insertBlocks('end', [{ paragraph: 'One' }, { paragraph: 'Two' }]), addTable('end', [['a', 'b'], ['c', 'd']]))
    const before = order.body(reader), [, one = '', two = ''] = before.ids
    changed(file, setText(one, 'Other words'))
    expect(order.body(reader)).toBe(before)
    changed(file, splitParagraph(one, 3))
    expect(order.body(reader).ids.length).toBe(before.ids.length + 1)
    expect(order.body(reader).at.get(two)).toBe((before.at.get(two) ?? 0) + 1)
    changed(file, deleteBlocks([one]))
    expect(order.body(reader).at.has(one)).toBe(false)
    expect(order.body(reader).ids).toEqual(new ParagraphOrder().body(reader).ids)
  })
})
