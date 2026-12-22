import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, writeDeck, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, reopened, TryDeck, syntheticWave } from './try-deck.ts'
const slide = 'Slide 1',
  at = slide + '/Voice',
  title = slide + '/Title 1'
const insert = { edit: 'setMedia', at: slide, upload: 'u_audio', name: 'Voice' }
const clip = { startMs: 200, endMs: 1600, fadeInMs: 50, fadeOutMs: 100, bookmarks: [{ name: 'Repeat', atMs: 600 }] }
const change = { edit: 'setMedia', at, ...clip, playback: 'automatic' }
function prepared() {
  const book = new TryDeck()
  book.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'One' })
  return book
}
function detail(deck: DeckReader, role: 'editor' | 'viewer' = 'editor') {
  const value = read(deck, { what: 'content', place: at, role, after: undefined, limit: 100 })
  return isRefusal(value) ? value : value.text?.[0]
}
function native(deck: DeckReader) {
  const path = deck.slides[0]?.path
  if (path === undefined) throw new Error('Missing slide')
  const file = OfficePackage.open(asFile(deck))
  const xml = file.text(path) ?? ''
  const number = /<p:cNvPr id="(\d+)" name="Voice"/.exec(xml)?.[1]
  expect(number).toBeDefined()
  expect(xml).toContain('ppaction://media')
  expect(xml).toContain('<p:audio>')
  expect(xml).toContain('<p:spTgt spid="' + number + '"')
  const relations = file.text(path.replace(/([^/]+)$/, '_rels/$1.rels')) ?? ''
  for (const [kind, id] of [
    ['audio', /<a:audioFile [^>]*r:link="([^"]+)"/.exec(xml)?.[1]],
    ['media', /<p14:media [^>]*r:embed="([^"]+)"/.exec(xml)?.[1]],
  ]) {
    expect(id).toBeDefined()
    const rel = relations
      .split('<Relationship ')
      .find((s) => s.includes('Id="' + id + '"'))
      ?.split('/>')[0]
    expect(rel).toContain('/relationships/' + kind + '"')
    expect(rel).toContain('.wav"')
  }
  const parts = file.paths.filter((p) => p.endsWith('.wav'))
  expect(parts).toHaveLength(1)
  expect(file.bytes(parts[0] ?? '')).toEqual(syntheticWave())
  return xml
}
it('D11 D06 binds uploaded audio to a slide object and reopens the original PCM source through undo and replay [cap:SL-42] [cap:CMD-DECK-SET-MEDIA]', () => {
  const book = prepared(),
    before = book.save()
  const added = book.tries(insert)
  expect(isRefusal(added)).toBe(false)
  if (isRefusal(added)) return
  expect(native(book.deck)).toContain('evt="onClick"')
  expect(detail(reopened(book.deck))).toMatchObject({
    media: { kind: 'audio', format: 'audio/wav', durationMs: 2000, startMs: 0, endMs: 2000, playback: 'click' },
  })
  book.shared.takeBack(added)
  expect(book.save()).toEqual(before)
  book.shared.replay(added)
  native(reopened(book.deck))
})
it('D11 P08 stores trims, fades and cues alongside other builds but excludes private media from viewer downloads [cap:SL-42] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', () => {
  const book = prepared()
  expect(isRefusal(book.tries(insert))).toBe(false)
  const changed = book.does(change)
  const xml = native(book.deck)
  expect(xml).toContain('<p14:trim st="200" end="400"')
  expect(xml).toContain('<p14:fade in="50" out="100"')
  expect(xml).toContain('<p14:bmk name="Repeat" time="600"')
  expect(xml).not.toContain('evt="onClick"')
  book.shared.takeBack(changed)
  expect(detail(book.deck)).toMatchObject({ media: { bookmarks: [], playback: 'click' } })
  book.shared.replay(changed)
  book.does({ edit: 'setBuilds', slide, builds: [{ at: title, phase: 'entrance', durationMs: 120 }] })
  const again = reopened(book.deck)
  expect(detail(again)).toMatchObject({ media: { ...clip, playback: 'automatic' } })
  expect(detail(again, 'viewer')).not.toHaveProperty('media')
  const clean = OfficePackage.open(writeDeck(again, { copy: 'clean' }).bytes)
  expect(clean.paths.some((p) => p.endsWith('.wav'))).toBe(false)
  const shown = clean.text(again.slides[0]?.path ?? '') ?? ''
  expect(shown).toContain('Voice')
  expect(shown).not.toContain('Repeat')
  expect(shown).not.toContain('p14:media')
  expect(shown).not.toContain('p:audio')
  const imported = new TryDeck(saveSnapshot(again))
  const gone = imported.does({ edit: 'deleteShapes', shapes: [at] })
  const output = OfficePackage.open(asFile(imported.deck)).text(again.slides[0]?.path ?? '')
  expect(output).not.toContain('<p:audio')
  expect(output).toContain('<p:animEffect')
  imported.shared.takeBack(gone)
  expect(native(imported.deck)).toContain('<p:animEffect')
})
it('D11 D10 refuses missing or invalid sources and out-of-clip bookmarks without changing stored media [cap:SL-42] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', () => {
  const book = prepared()
  expect(isRefusal(book.tries({ ...insert, ...clip }))).toBe(false)
  const before = book.save()
  for (const attempt of [
    { ...insert, upload: 'u_gone' },
    { ...insert, upload: 'u_logo' },
    { ...insert, at: title },
    { ...change, at: title },
    { ...change, startMs: 1600 },
    { ...change, endMs: 2001 },
    { ...change, startMs: 601 },
    { ...change, endMs: 600 },
    { ...change, fadeInMs: 1350 },
    { ...change, bookmarks: [...clip.bookmarks, ...clip.bookmarks] },
  ]) {
    expect(isRefusal(book.tries(attempt))).toBe(true)
  }
  expect(book.save()).toEqual(before)
  book.does({ ...change, startMs: 600 })
  expect(detail(reopened(book.deck))).toMatchObject({ media: { ...clip, startMs: 600 } })
  const other = readDeck(
    changedFile(asFile(book.deck), (p, xml) =>
      p === book.deck.slides[0]?.path ? xml.replace('<p:cMediaNode', '<p:cMediaNode numSld="2"') : xml,
    ),
  ).deck
  const imported = new TryDeck(saveSnapshot(other))
  expect(imported.tries(change)).toHaveProperty('refused', 'unsupported')
  expect(native(imported.deck)).toContain('numSld="2"')
})
