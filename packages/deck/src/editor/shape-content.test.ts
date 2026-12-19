import { OpenArtifact } from '@office/core'
import { expect, it } from 'vitest'
import { findPlace } from '../model/address.ts'
import type { Deck, DeckReader } from '../model/deck.ts'
import { deck, emptyDeck, saveSnapshot } from '../public.ts'
import { contentOf } from './shape-content.ts'

const now = '2026-12-19T00:00:00.000Z', dot = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='), (c) => c.charCodeAt(0))
it('D12 a picture can be compared with how it was when it was cut', () => {
  let made = 0
  const file = new OpenArtifact<DeckReader, Deck>(deck, saveSnapshot(emptyDeck('Plan'))), context = { ids: { next: () => `h${(++made).toString(36).padStart(8, '0')}` }, author: 'u_me', authorName: 'Ada', now, linked: () => undefined, upload: () => dot }
  const does = (edit: string, more: Readonly<Record<string, unknown>>): void => { expect(file.request([{ edit, ...more }], context, { now, fresh: 'no' })).not.toHaveProperty('refusal') }
  does('addSlide', { layout: 'Title Only', where: 'end' })
  does('addPicture', { at: 'Slide 1', upload: 'u_dot', description: 'A dot', name: 'Dot' })
  const picture = findPlace(file.reader, 'Slide 1/Dot')
  expect(picture?.shape).toBeDefined()
  const before = contentOf(file.reader, picture?.slide.id ?? '', [picture?.shape?.id ?? ''])
  does('cropPicture', { picture: 'Slide 1/Dot', left: 0.1 })
  expect(contentOf(file.reader, picture?.slide.id ?? '', [picture?.shape?.id ?? ''])).not.toBe(before)
})
