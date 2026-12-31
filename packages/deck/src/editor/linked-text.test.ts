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
import { expect, it } from 'vitest'
import { findPlace } from '../model/address.ts'
import type { Deck, DeckReader } from '../model/deck.ts'
import { bodyIn } from '../model/shape-body.ts'
import { bodyText } from '../model/text-body.ts'
import { deck, layoutsOf } from '../public.ts'
import { overLinks } from './linked-text.ts'
import { addShape, addSlide, setText } from './raw-edits.ts'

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
const says = (file: OpenArtifact<DeckReader, Deck>, ...edits: readonly RawEdit[]): string | undefined => {
  const done = file.request(edits, context, undefined)
  return 'refusal' in done ? (isRefusal(done.refusal) ? done.refusal.message : 'refused') : undefined
}
it('L09 asks before typing over a linked number, exactly where the engine does not let it go unasked, and keeps the digits that stay', () => {
  const start = new OpenArtifact<DeckReader, Deck>(deck, deck.empty('Plan')),
    box = { x: 10, y: 10, width: 300, height: 80 }
  expect(
    says(
      start,
      addSlide(layoutsOf(start.reader)[0]?.name ?? '', 'end'),
      addShape('Slide 1', 'text', box, {
        name: 'Words',
        text: [
          { text: 'First\nNet debt is ' },
          { linked: { artifact: 'a_1', address: 'Model!C12' } },
          { text: ' million\nLast' },
        ],
      }),
    ),
  ).toBe(undefined)
  const saved = start.save(),
    { reader } = new OpenArtifact<DeckReader, Deck>(deck, saved),
    place = findPlace(reader, 'Slide 1/Words'),
    at = `${place?.slide.id ?? ''}/${place?.shape?.id ?? ''}`,
    body = place?.shape === undefined ? undefined : bodyIn(place.shape, undefined)
  if (body === undefined) throw new Error('There is no text')
  const text = bodyText(body),
    answers = new Set<boolean>()
  for (let from = 0; from <= text.length; from++)
    for (const to of [from, from + 1, 20, 24, text.length]) {
      if (to < from || to > text.length) continue
      const { part, text: put, link } = overLinks(reader, at, body, { from, to }, 'x'),
        file = new OpenArtifact<DeckReader, Deck>(deck, saved),
        asked = new OpenArtifact<DeckReader, Deck>(deck, saved)
      expect([from, to, link !== undefined]).toEqual([from, to, says(asked, setText(at, put, part)) !== undefined])
      expect(says(file, setText(at, put, part, true))).toBe(undefined)
      const shape = findPlace(file.reader, at)?.shape
      if (link !== undefined)
        expect([from, to, shape === undefined ? '' : bodyText(bodyIn(shape, undefined))]).toEqual([
          from,
          to,
          `${text.slice(0, from)}x${text.slice(to)}`,
        ])
      answers.add(link !== undefined)
    }
  expect(answers.size).toBe(2)
})
