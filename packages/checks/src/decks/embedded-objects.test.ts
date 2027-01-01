import { isRefusal, type Role } from '@office/core'
import { openSnapshot, read, readDeck, snapshotFor, writeDeck, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { filesToEmbed } from './files-to-embed.ts'
import { asFile, moviePoster, partsWith, TryDeck } from './try-deck.ts'

const slide = 'Slide 1',
  at = `${slide}/Budget`,
  insert = { edit: 'setObject', at: slide, upload: 'u_workbook', name: 'Budget' }
const bytesOf = (id: string) => {
  const bytes = filesToEmbed.get(id)
  if (bytes === undefined) throw new Error(`No file is called ${id}`)
  return bytes
}
function prepared() {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Plan' })
  return file
}
function about(deck: DeckReader, place = at, role: Role = 'editor'): unknown {
  const part = read(deck, { what: 'object', place: `Embedded file of ${place}`, role, after: undefined, limit: 10 })
  return isRefusal(part)
    ? part.refused
    : Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(part.objects?.[0]?.text ?? 'null'))
}
function native(bytes: Uint8Array) {
  const file = OfficePackage.open(bytes),
    path = file.paths.find((p) => p.startsWith('ppt/slides/slide')) ?? '',
    xml = file.text(path) ?? '',
    object = /<p:oleObj [^>]*>/.exec(xml)?.[0] ?? '',
    target = (id: string | undefined) => file.relations(path).find((r) => r.id === id),
    embedded = target(/r:id="([^"]+)"/.exec(object)?.[1]),
    shown = target(/<p:oleObj .*?r:embed="([^"]+)"/s.exec(xml)?.[1])
  return {
    program: /progId="([^"]+)"/.exec(object)?.[1],
    icon: /showAsIcon="([^"]+)"/.exec(object)?.[1],
    relation: embedded?.type.split('/').at(-1),
    type: file.contentType(embedded?.target ?? ''),
    bytes: file.bytes(embedded?.target ?? ''),
    preview: file.bytes(shown?.target ?? ''),
    frame: /<p:xfrm>.*?<\/p:xfrm>/s.exec(xml)?.[0],
    embeddings: file.paths.filter((p) => p.includes('embeddings/')).length,
  }
}
it('D10 F04 embeds a workbook, a document and a deck byte for byte and reopens them behind a picture or an icon [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', () => {
  const office = 'application/vnd.openxmlformats-officedocument.'
  for (const [upload, kind, program, type] of [
    ['u_workbook', 'spreadsheet', 'Excel.Sheet.12', `${office}spreadsheetml.sheet`],
    ['u_letter', 'document', 'Word.Document.12', `${office}wordprocessingml.document`],
    ['u_show', 'deck', 'PowerPoint.Show.12', `${office}presentationml.presentation`],
  ] as const) {
    const file = prepared()
    expect(file.tries({ ...insert, upload })).not.toHaveProperty('refused')
    const plain = native(asFile(file.deck))
    expect(plain).toMatchObject({
      program,
      type,
      icon: '1',
      relation: 'package',
      bytes: bytesOf(upload),
      embeddings: 1,
    })
    expect(about(file.deck)).toEqual({ kind, bytes: bytesOf(upload).length, preview: 'icon', linked: false })
    file.does({ edit: 'setObject', at, preview: 'u_poster' })
    const pictured = native(asFile(readDeck(asFile(file.deck)).deck))
    expect(pictured).toMatchObject({ program, bytes: bytesOf(upload), preview: moviePoster, frame: plain.frame })
    expect(pictured.icon).toBeUndefined()
    expect(about(readDeck(asFile(file.deck)).deck)).toMatchObject({ kind, preview: 'picture' })
  }
})
it('D10 replaces the file of an object inside a group without moving it and undoes and redoes the exact bytes [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', () => {
  const file = prepared(),
    position = { x: 100, y: 200, width: 240, height: 120 }
  file.does({ ...insert, preview: 'u_poster', position })
  file.does({ edit: 'addShape', slide, kind: 'rect', name: 'Box', position: { x: 400, y: 200, width: 80, height: 60 } })
  file.does({ edit: 'addComment', at, text: 'Is this final?' })
  file.does({ edit: 'groupShapes', group: true, shapes: [at, `${slide}/Box`] })
  const before = native(asFile(file.deck)),
    ids = file.shapes(1).map((s) => [s.id, s.name])
  const changed = file.does({ edit: 'setObject', at, upload: 'u_letter' })
  const after = native(asFile(file.deck))
  expect(after).toMatchObject({ program: 'Word.Document.12', icon: '1', bytes: bytesOf('u_letter'), embeddings: 1 })
  expect(after.frame).toBe(before.frame)
  expect(file.shapes(1).map((s) => [s.id, s.name])).toEqual(ids)
  expect(file.deck.margin.comments.map((c) => file.deck.addressOf(c.at))).toEqual([at])
  file.shared.takeBack(changed)
  expect(native(asFile(file.deck))).toEqual(before)
  file.shared.replay(changed)
  expect(native(asFile(file.deck))).toEqual(after)
  file.does({ edit: 'setObject', at, upload: 'u_second', preview: 'u_poster' })
  expect(native(asFile(file.deck))).toMatchObject({ bytes: bytesOf('u_second'), preview: moviePoster })
})
it('F04 P03 refuses macros, passwords, archives, damaged files and places that hold no object without changing the deck [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', () => {
  const file = prepared()
  file.does(insert)
  const start = file.save()
  for (const [edit, refused] of [
    [{ ...insert, upload: 'u_macros' }, 'unsupported'],
    [{ ...insert, upload: 'u_locked' }, 'unsupported'],
    [{ ...insert, upload: 'u_archive' }, 'unsupported'],
    [{ ...insert, upload: 'u_damaged' }, 'unsupported'],
    [{ ...insert, upload: 'u_broken' }, 'unsupported'],
    [{ ...insert, upload: 'u_logo' }, 'unsupported'],
    [{ ...insert, upload: 'u_gone' }, 'invalid'],
    [{ edit: 'setObject', at: slide, name: 'Empty' }, 'invalid'],
    [{ edit: 'setObject', at, name: 'Other' }, 'invalid'],
    [{ edit: 'setObject', at }, 'invalid'],
    [{ edit: 'setObject', at, preview: 'u_letter' }, 'invalid'],
    [{ edit: 'setObject', at: `${slide}/Title 1`, upload: 'u_letter' }, 'unsupported'],
    [{ edit: 'setObject', at: 'Slide 7', upload: 'u_letter' }, 'invalid'],
  ] as const) {
    const answer = file.tries(edit)
    expect([edit, isRefusal(answer) ? answer.refused : 'accepted']).toEqual([edit, refused])
  }
  expect(file.save()).toEqual(start)
})
it('P11 gives viewers and clean copies the preview without the embedded file or facts about it [cap:SL-35]', () => {
  const file = prepared()
  file.does({ ...insert, preview: 'u_poster' })
  const viewer = snapshotFor(file.deck, 'viewer'),
    clean = writeDeck(file.deck, { copy: 'clean' }).bytes
  for (const bytes of [asFile(openSnapshot(viewer)), clean]) {
    expect(native(bytes)).toMatchObject({ program: undefined, embeddings: 0 })
    expect(partsWith(bytes, 'oleObj')).toEqual([])
    expect(OfficePackage.open(bytes).paths.some((p) => p.startsWith('ppt/media/'))).toBe(true)
  }
  expect(about(file.deck, at, 'viewer')).toBe('not_allowed')
  expect(about(file.deck, `${slide}/Title 1`)).toBe('invalid')
})
