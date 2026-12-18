import { OpenArtifact, type Context, type RawEdit } from '@office/core'
import { cameBack, deck, openSnapshot, readDeck, saveSnapshot, writeDeck } from '@office/deck'
import { describe, expect, it } from 'vitest'

const now = '2026-12-19T00:00:00Z', size = 200
const idsFrom = (start: string): Context['ids'] => { let made = 0; return { next: () => `${start}${(++made).toString(36)}` } }
const after = (snapshot: Uint8Array, start: string, edits: readonly RawEdit[]): Uint8Array => {
  const file = new OpenArtifact(deck, snapshot), done = file.request(edits, { ids: idsFrom(start), author: 'u_me', now, linked: () => undefined, upload: () => undefined }, { now, fresh: 'no' })
  if ('refusal' in done) throw new Error(done.refusal.message)
  return file.save()
}
const officeFile = (snapshot: Uint8Array): Uint8Array => writeDeck(openSnapshot(snapshot)).bytes
describe('how long an uploaded deck takes to compare', () => {
  it('F11 finds three changes among 200 slides within 10 seconds', () => {
    const slides = Array.from({ length: size }, (_, n) => ({ edit: 'addSlide', layout: 'Title and Content', title: `Slide about ${n}`, texts: [Array.from({ length: 12 }, (_x, i) => `Point ${i} of ${n} with some words in it`).join('\n')] }))
    const mine = after(deck.empty('Long'), 's', slides), gave = officeFile(mine)
    const came = officeFile(after(saveSnapshot(readDeck(gave).deck), 'w', [{ edit: 'setText', at: 'Slide 150/Title 1', text: 'Changed in PowerPoint' }, { edit: 'setSlide', slide: 'Slide 90', hidden: true }, { edit: 'deleteSlides', slides: ['Slide 20'] }]))
    const from = performance.now(), told = cameBack({ mine, gave, came, name: 'Long.pptx', now, ids: idsFrom('r') }), took = performance.now() - from
    process.stdout.write(`an upload of ${came.length} bytes was compared in ${took.toFixed(0)} ms\n`)
    expect(told).toMatchObject({ edits: { length: 3 }, asks: [], notes: [] })
    expect(took).toBeLessThan(10_000)
  }, 120_000)
})
