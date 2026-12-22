import { isRefusal } from '@office/core'
import { read, writeDeck, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, moviePoster, reopened, syntheticMovie, TryDeck } from './try-deck.ts'
const slide = 'Slide 1',
  place = slide + '/Clip'
const movie = {
  edit: 'setMedia',
  at: slide,
  upload: 'u_video',
  poster: 'u_poster',
  name: 'Clip',
  position: { x: 135, y: 45, width: 480, height: 270 },
}
const trim = { startMs: 300, endMs: 1700, fadeInMs: 100, fadeOutMs: 100, bookmarks: [{ name: 'Blue', atMs: 1250 }] }
function prepared() {
  const book = new TryDeck()
  book.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'setMedia', at: slide, upload: 'u_audio', name: 'Voice' },
  )
  return book
}
function info(deck: DeckReader, role: 'editor' | 'viewer' = 'editor') {
  const result = read(deck, { what: 'content', place, role, after: undefined, limit: 100 })
  return isRefusal(result) ? result : result.text?.[0]
}
it('D11 D10 D06 keeps the video, valid PNG poster and independent audio after a trim, reopen, undo and replay [cap:SL-43] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', () => {
  const book = prepared(),
    before = book.save()
  const added = book.tries(movie)
  expect(isRefusal(added)).toBe(false)
  if (isRefusal(added)) return
  const changed = book.does({ edit: 'setMedia', at: place, ...trim })
  const again = reopened(book.deck)
  expect(info(again)).toMatchObject({
    media: {
      kind: 'video',
      format: 'video/mp4',
      width: 96,
      height: 54,
      durationMs: 2000,
      poster: 'image/png',
      playback: 'click',
      ...trim,
    },
  })
  const file = OfficePackage.open(asFile(again)),
    path = again.slides[0]?.path ?? ''
  const xml = file.text(path) ?? '',
    rels = file.text(path.replace(/([^/]+)$/, '_rels/$1.rels')) ?? ''
  expect(xml).toContain('<p:video>')
  expect(xml).toContain('<p:audio>')
  expect(xml).toContain('<p14:trim st="300" end="300"')
  const video = xml.split('<p:pic>').find((part) => part.includes('name="Clip"')) ?? ''
  const number = /<p:cNvPr id="(\d+)" name="Clip"/.exec(video)?.[1]
  expect(number).toBeDefined()
  expect(xml.split('<p:video>')[1]).toContain('<p:spTgt spid="' + number + '"')
  const targets = (tag: string, key: string) => {
    const start = video.split('<' + tag + ' ')[1]?.split('>')[0] ?? ''
    const id = start.split('r:' + key + '="')[1]?.split('"')[0]
    expect(id).toBeDefined()
    return rels
      .split('<Relationship ')
      .find((r) => r.includes('Id="' + id + '"'))
      ?.split('/>')[0]
  }
  const media = targets('p14:media', 'embed'),
    link = targets('a:videoFile', 'link'),
    cover = targets('a:blip', 'embed')
  expect(media).toContain('/relationships/media"')
  expect(link).toContain('/relationships/video"')
  expect(cover).toContain('/relationships/image"')
  const mp4 = file.paths.filter((name) => name.endsWith('.mp4'))
  expect(mp4).toHaveLength(1)
  expect(file.bytes(mp4[0] ?? '')).toEqual(syntheticMovie())
  expect(media).toContain(mp4[0]?.split('/').at(-1))
  expect(link).toContain(mp4[0]?.split('/').at(-1))
  const poster = file.paths.find(
    (p) => p.endsWith('.png') && Buffer.from(file.bytes(p) ?? []).equals(Buffer.from(moviePoster)),
  )
  expect(poster).toBeDefined()
  expect(cover).toContain(poster?.split('/').at(-1))
  book.shared.takeBack(changed)
  expect(info(book.deck)).toMatchObject({ media: { startMs: 0, endMs: 2000, bookmarks: [] } })
  book.shared.takeBack(added)
  expect(book.save()).toEqual(before)
  book.shared.replay(added)
  book.shared.replay(changed)
  expect(info(book.deck)).toEqual(info(again))
})
it('D11 P08 keeps the complete validated PNG poster instead of exposing source frames, audio or cue names to a viewer [cap:SL-43] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', () => {
  const book = prepared()
  expect(isRefusal(book.tries({ ...movie, ...trim }))).toBe(false)
  expect(info(book.deck, 'viewer')).not.toHaveProperty('media')
  const clean = OfficePackage.open(writeDeck(book.deck, { copy: 'clean' }).bytes)
  expect(clean.paths.some((path) => path.endsWith('.mp4') || path.endsWith('.wav'))).toBe(false)
  expect(
    clean.paths.some(
      (path) => path.endsWith('.png') && Buffer.from(clean.bytes(path) ?? []).equals(Buffer.from(moviePoster)),
    ),
  ).toBe(true)
  const shown = clean.text(book.deck.slides[0]?.path ?? '')
  expect(shown).toContain('Clip')
  expect(shown).not.toContain('Blue')
  expect(shown).not.toContain('p14:media')
  expect(shown).not.toContain('p:video')
})
it('D11 D10 refuses missing, corrupted or wrong posters, external video data and truncated media without touching existing clips [cap:SL-43] [cap:CMD-DECK-SET-MEDIA]', () => {
  const book = prepared()
  expect(isRefusal(book.tries(movie))).toBe(false)
  const before = book.save()
  for (const invalid of [
    { poster: undefined },
    { poster: 'u_audio' },
    { poster: 'u_gone' },
    { poster: 'u_logo' },
    { upload: 'u_external' },
    { upload: 'u_truncated' },
    { upload: 'u_audio' },
    { upload: 'u_gone' },
  ]) {
    expect(isRefusal(book.tries({ ...movie, name: 'Invalid', ...invalid }))).toBe(true)
  }
  expect(book.save()).toEqual(before)
})
