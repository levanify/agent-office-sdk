import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, reopened, TryDeck } from './try-deck.ts'
const slide = 'Slide 1',
  at = slide + '/Moving',
  trigger = slide + '/Start',
  still = slide + '/Still'
const points = [
  { x: 0.25, y: 0 },
  { x: 0.25, y: 0.5 },
]
const route = { at, trigger, points, durationMs: 510 }
const edit = { edit: 'setBuilds', slide }
const saved = { motionPath: { trigger, points, durationMs: 510 } }
function prepared() {
  const book = new TryDeck()
  book.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'addSlide', layout: 'Title Only', where: 'end' },
  )
  for (const [i, name] of ['Start', 'Moving', 'Still'].entries()) {
    book.does({
      edit: 'addShape',
      name,
      slide,
      kind: 'rect',
      position: { x: 20 + i * 90, y: 35, width: 80, height: 45 },
    })
  }
  return book
}
function detail(deck: DeckReader, place: string, role: 'viewer' | 'editor' = 'editor') {
  const value = read(deck, { what: 'content', place, role, after: undefined, limit: 100 })
  return isRefusal(value) ? value : value.text?.[0]
}
function native(deck: DeckReader) {
  const path = deck.slides[0]?.path
  if (path === undefined) throw new Error('Missing slide')
  return OfficePackage.open(asFile(deck)).text(path)
}
function boundPath(deck: DeckReader) {
  const xml = native(deck)
  if (xml === undefined) throw new Error('Missing slide XML')
  const source = /<p:cNvPr id="(\d+)" name="Start"/.exec(xml)?.[1]
  const target = /<p:cNvPr id="(\d+)" name="Moving"/.exec(xml)?.[1]
  expect(source).toBeDefined()
  expect(target).toBeDefined()
  expect(source).not.toBe(target)
  expect(/<p:cond[^>]+evt="onClick"[^>]*><p:tgtEl><p:spTgt spid="(\d+)"/.exec(xml)?.[1]).toBe(source)
  expect(
    /<p:animMotion [^>]*path="M 0 0 L 0.25 0 L 0.25 0.5 E"[^>]*><p:cBhvr><p:cTn[^>]*\/><p:tgtEl><p:spTgt spid="(\d+)"/.exec(
      xml,
    )?.[1],
  ).toBe(target)
}
it('D11 D06 checks native click bindings and seeks a reopened polyline without moving neighbors [cap:SL-41] [cap:CMD-DECK-SET-BUILDS]', () => {
  const book = prepared()
  const applied = book.tries({ ...edit, paths: [route] })
  expect(isRefusal(applied)).toBe(false)
  if (isRefusal(applied)) return
  const xml = native(book.deck)
  expect(xml).toContain('nodeType="interactiveSeq"')
  boundPath(book.deck)
  const again = reopened(book.deck)
  boundPath(again)
  expect(detail(again, at)).toMatchObject(saved)
  for (const [time, x, y] of [
    [0, 0, 0],
    [120, 120, 0],
    [240, 240, 0],
    [340, 240, 100],
    [510, 240, 270],
    [700, 240, 270],
    [120, 120, 0],
  ]) {
    expect(detail(again, at + '/at ' + time + ' ms')).toMatchObject({ motion: { offset: { x, y } } })
    expect(detail(again, still + '/at ' + time + ' ms')).not.toHaveProperty('motion.offset')
  }
  book.shared.takeBack(applied)
  expect(detail(book.deck, at)).not.toHaveProperty('motionPath')
  book.shared.replay(applied)
  expect(detail(book.deck, at)).toMatchObject(saved)
})
it('D11 D06 restores native bindings after deleting either endpoint and preserves independent builds [cap:SL-41] [cap:CMD-DECK-SET-BUILDS]', () => {
  const book = prepared(),
    pulse = { at: still, phase: 'emphasis', durationMs: 600 }
  book.does({ ...edit, builds: [pulse] })
  expect(isRefusal(book.tries({ ...edit, paths: [route] }))).toBe(false)
  expect(detail(book.deck, still)).toMatchObject({ builds: [{ phase: 'emphasis' }] })
  book.does({ ...edit, builds: [{ ...pulse, phase: 'entrance' }] })
  expect(detail(reopened(book.deck), at)).toMatchObject(saved)
  for (const address of [trigger, at]) {
    const removed = book.does({ edit: 'deleteShapes', shapes: [address] })
    expect(native(book.deck)).not.toContain('p:animMotion')
    expect(detail(reopened(book.deck), still)).toMatchObject({ builds: [{ phase: 'entrance' }] })
    book.shared.takeBack(removed)
    boundPath(book.deck)
    expect(detail(book.deck, at)).toMatchObject(saved)
  }
  book.does({ ...edit, paths: [] })
  expect(detail(book.deck, at)).not.toHaveProperty('motionPath')
  expect(detail(book.deck, still)).toMatchObject({ builds: [{ phase: 'entrance' }] })
})
it('D11 P08 D06 preserves native targets after invalid routes and protects hidden triggers [cap:SL-41] [cap:CMD-DECK-SET-BUILDS]', () => {
  const book = prepared()
  expect(isRefusal(book.tries({ ...edit, paths: [route] }))).toBe(false)
  const before = book.save()
  for (const bad of [
    { points: [] },
    { durationMs: 0 },
    { trigger: 'Slide 2/Title 1' },
    { at: 'Slide 2/Title 1' },
    { points: [{ x: 0, y: 0 }] },
    { points: [{ x: 9, y: 0 }] },
    { trigger: 'Slide 1/Gone' },
  ]) {
    expect(book.tries({ ...edit, paths: [{ ...route, ...bad }] })).toHaveProperty('refused', 'invalid')
    expect(book.save()).toEqual(before)
  }
  expect(book.tries({ ...edit, paths: [route, route] })).toHaveProperty('refused', 'invalid')
  boundPath(book.deck)
  const hidden = readDeck(
    changedFile(asFile(book.deck), (p, xml) =>
      p === book.deck.slides[0]?.path ? xml.replace('name="Start"', 'name="Start" hidden="1"') : xml,
    ),
  ).deck
  expect(detail(hidden, at, 'viewer')).not.toHaveProperty('motionPath')
  const imported = new TryDeck(saveSnapshot(hidden))
  expect(imported.tries({ ...edit, paths: [route] })).toHaveProperty('refused', 'invalid')
  book.does({ ...edit, paths: [] })
  book.does({ edit: 'setNavigation', at: trigger, trigger: 'click', action: { slide: 'Slide 2' } })
  expect(book.tries({ ...edit, paths: [route] })).toHaveProperty('refused', 'invalid')
})
