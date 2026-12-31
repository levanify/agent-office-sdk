import { Schema } from 'effect'
import {
  Address,
  Amount,
  ArtifactId,
  isRefusal,
  OpenArtifact,
  type Context,
  type LinkedRange,
  type RawEdit,
} from '@office/core'
import { describe, expect, it } from 'vitest'
import type { Doc, DocReader } from '../model/doc.ts'
import { doc } from '../public.ts'
import { linkTouched } from './linked-words.ts'
import { insertBlocks, setText } from './raw-edits.ts'

let made = 0
const linked = (artifact: string, address: string): LinkedRange => ({
  artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
  address: Schema.decodeUnknownSync(Address)(address),
  revision: 4,
  mark: 'm1',
  format: '#,##0.0',
  rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(48.2) }]],
  shown: [['48.2']],
  old: false,
})
const context: Context = {
  ids: { next: () => `h${(++made).toString(36).padStart(8, '0')}` },
  author: 'u_me',
  authorName: 'Ada',
  now: '2026-12-19T00:00:00.000Z',
  linked,
  upload: () => undefined,
}
const says = (file: OpenArtifact<DocReader, Doc>, edit: RawEdit): string | undefined => {
  const done = file.request([edit], context, { now: context.now, fresh: 'no' })
  return 'refusal' in done ? (isRefusal(done.refusal) ? done.refusal.message : 'refused') : undefined
}
const textOf = (reader: DocReader): string =>
  reader.paragraphs
    .slice(0, 1)
    .map((p) => reader.inline(p).text)
    .join('')
describe('typing at a linked number', () => {
  it('L11 asks exactly where the engine does not let the link go unasked', () => {
    const start = new OpenArtifact<DocReader, Doc>(doc, doc.empty('Plan'))
    expect(
      says(
        start,
        insertBlocks('start', [
          {
            paragraph: [
              { text: 'Net debt is ' },
              { linked: { artifact: 'a_1', address: 'Model!C12' } },
              { text: ' million' },
            ],
          },
        ]),
      ),
    ).toBe(undefined)
    const saved = start.save(),
      { reader } = new OpenArtifact<DocReader, Doc>(doc, saved),
      block = reader.margin.links[0]?.at.split('/')[0] ?? '',
      answers = new Set<boolean>()
    for (let from = 10; from < 19; from++)
      for (const to of [from, from + 1, 14, 17, 19]) {
        if (to < from) continue
        const asks = linkTouched(reader, block, from, to) !== undefined
        expect([from, to, asks]).toEqual([
          from,
          to,
          says(new OpenArtifact<DocReader, Doc>(doc, saved), setText(block, 'x', { from, to })) !== undefined,
        ])
        answers.add(asks)
        const file = new OpenArtifact<DocReader, Doc>(doc, saved)
        expect(says(file, { ...setText(block, 'x', { from, to }), linksMayGo: true })).toBe(undefined)
        expect(textOf(file.reader)).toBe(`${textOf(reader).slice(0, from)}x${textOf(reader).slice(to)}`)
      }
    expect(answers.size).toBe(2)
  })
})
