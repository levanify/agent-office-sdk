import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { filled, asFile, reopened, changedFile, TryDeck } from './try-deck.ts'

function inspect(deck: DeckReader, place: string, role: 'viewer' | 'editor' = 'editor') {
  const result = read(deck, { what: 'content', place, role, after: undefined, limit: 100 })
  return isRefusal(result) ? result : result.text?.[0]
}
function grouped() {
  const book = filled(),
    group = book.shapes(3).find((s) => s.kind === 'group')
  if (group === undefined) throw new Error('Missing group')
  const at = 'Slide 3/' + group.name
  const enter = { at, phase: 'entrance', durationMs: 400, delayMs: 100 }
  const leave = { at, phase: 'exit', durationMs: 200 }
  const pulse = { at, phase: 'emphasis', durationMs: 600 }
  const edit = { edit: 'setBuilds', slide: 'Slide 3' }
  return { book, at, enter, leave, pulse, edit }
}
it('D11 D06 reorders two builds on a group and seeks the reopened timeline through entrance, pulse and exit [cap:SL-39]', () => {
  const { book, at, enter, leave, pulse, edit } = grouped()
  expect(isRefusal(book.tries({ ...edit, builds: [pulse, enter, leave] }))).toBe(false)
  const changed = book.does({ ...edit, builds: [enter, pulse, leave] })
  const ordered = [
    { order: 1, phase: 'entrance', startMs: 100, durationMs: 400 },
    { order: 2, phase: 'emphasis', startMs: 500, durationMs: 600 },
    { order: 3, phase: 'exit', startMs: 1100, durationMs: 200 },
  ]
  expect(inspect(book.deck, at)).toMatchObject({ builds: ordered })
  book.shared.takeBack(changed)
  expect(inspect(book.deck, at)).toMatchObject({
    builds: [{ phase: 'emphasis' }, { phase: 'entrance' }, { phase: 'exit' }],
  })
  book.shared.replay(changed)
  const path = book.deck.slides[2]?.path
  if (path === undefined) throw new Error('Missing third slide')
  const xml = OfficePackage.open(asFile(book.deck)).text(path)
  expect(xml).toContain('p:animEffect')
  expect(xml).toContain('p:animScale')
  const again = reopened(book.deck)
  expect(inspect(again, at)).toMatchObject({ builds: ordered })
  for (const [atMs, opacity, scale] of [
    [0, 0, 1],
    [300, 0.5, 1],
    [800, 1, 1.15],
    [1200, 0.5, 1],
    [1300, 0, 1],
    [300, 0.5, 1],
  ]) {
    expect(inspect(again, at + '/at ' + atMs + ' ms')).toMatchObject({ motion: { atMs, opacity, scale } })
  }
  expect(inspect(again, 'Slide 3/Oval 2/at 300 ms')).toMatchObject({ motion: { opacity: 0.5, scale: 1 } })
  expect(inspect(again, 'Slide 3/Title 1/at 300 ms')).toMatchObject({ motion: { opacity: 1, scale: 1 } })
  book.does({ ...edit, builds: [] })
  expect(inspect(book.deck, at)).not.toHaveProperty('builds')
})
it('D11 P08 prefers literal shape names over seek syntax and restricts hidden motion targets for viewers [cap:SL-39]', () => {
  const book = filled(),
    at = 'Slide 1/Title 1'
  expect(
    isRefusal(
      book.tries({ edit: 'setBuilds', slide: 'Slide 1', builds: [{ at, phase: 'entrance', durationMs: 500 }] }),
    ),
  ).toBe(false)
  const path = book.deck.slides[0]?.path
  const id = book.shapes(1).find((s) => s.name === 'Title 1')?.id
  if (path === undefined || id === undefined) throw new Error('Missing title')
  const imported = (hidden: boolean) =>
    readDeck(
      changedFile(asFile(book.deck), (name, xml) =>
        name === path
          ? xml
              .replace('name="Content Placeholder 2"', 'name="Title 1/at 250 ms"')
              .replace('name="Title 1"', hidden ? 'name="Title 1" hidden="1"' : 'name="Title 1"')
          : xml,
      ),
    ).deck
  const named = imported(false)
  expect(inspect(named, at + '/at 250 ms')).toMatchObject({ text: 'First point\nSecond point' })
  expect(inspect(named, id + '/at 250 ms')).toMatchObject({ motion: { atMs: 250, opacity: 0.5 } })
  const concealed = imported(true)
  expect(inspect(concealed, id + '/at 250 ms', 'viewer')).toHaveProperty('refused', 'invalid')
  expect(inspect(concealed, id + '/at 250 ms', 'editor')).toMatchObject({ motion: { opacity: 0.5 } })
})
it('D11 D06 rejects wrong-slide targets and invalid timing and preserves unsupported imported animation [cap:SL-39]', () => {
  const { book, edit, enter } = grouped()
  expect(isRefusal(book.tries({ ...edit, builds: [enter] }))).toBe(false)
  const before = book.save()
  for (const bad of [
    { at: 'Slide 1/Title 1' },
    { at: 'Slide 3/Gone' },
    { durationMs: 0 },
    { delayMs: -1 },
    { phase: 'delete' },
  ]) {
    expect(book.tries({ ...edit, builds: [enter, { ...enter, ...bad }] })).toHaveProperty('refused', 'invalid')
    expect(book.save()).toEqual(before)
  }
  const copy = new TryDeck(
    saveSnapshot(
      readDeck(
        changedFile(asFile(book.deck), (path, xml) =>
          path === book.deck.slides[2]?.path ? xml.replace('filter="fade"', 'filter="blinds"') : xml,
        ),
      ).deck,
    ),
  )
  const original = copy.save()
  expect(copy.tries({ ...edit, builds: [] })).toHaveProperty('refused', 'unsupported')
  expect(copy.save()).toEqual(original)
})
