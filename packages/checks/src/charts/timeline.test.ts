import { isRefusal } from '@office/core'
import { changeFor, readDeck, shapesOn, snapshotFor, timelineOf, writeDeck, type DeckReader } from '@office/deck'
import { timeline, type Timeline } from '@office/draw'
import { at, numberAt, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, partsWith, reopened, TryDeck } from '../decks/try-deck.ts'

const leap = { anchor: 'launch' }, start = '2028-02-28', end = '2028-03-02'
const schedule: Timeline = {
  start, end, scale: 'day', locale: 'fr', today: '2028-03-01', anchors: [{ id: 'launch', date: '2028-02-29' }],
  rows: [
    { id: 'r1', label: 'Build', items: [
      { id: 'a', kind: 'bar', label: 'Draft', start: '2028-02-24', end: leap },
      { id: 'b', kind: 'arrow', label: 'Ship', start: '2028-03-01', end: '2028-03-10' },
      { id: 'c', kind: 'milestone', label: 'Ready', date: leap },
    ] },
    { id: 'r2', label: 'Check', items: [
      { id: 'd', kind: 'chevron', label: 'QA', start: leap, end: leap },
      { id: 'e', kind: 'pentagon', label: 'Accept', start: end, end },
      { id: 'f', kind: 'bar', label: 'Private forecast', start: '2029-01-01', end: '2029-01-10' },
    ] },
  ],
}
const position = { x: 40, y: 80, width: 800, height: 280 }
const input = { edit: 'addShape', slide: 'Slide 1', kind: 'timeline', name: 'Plan', position, timeline: schedule }
function blank() {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return file
}
function shape(deck: DeckReader, name: string) {
  const target = shapesOn(deck.tree(deck.slides[0]?.path ?? '')).find((s) => s.name === name)
  if (target === undefined) throw new Error('Missing ' + name)
  return target.element
}
function plotted(deck: DeckReader, name: string) {
  const part = shape(deck, 'Plan / ' + name), offset = at(part, 'p:spPr', 'a:xfrm', 'a:off'), size = at(part, 'p:spPr', 'a:xfrm', 'a:ext')
  return { x: numberAt(offset, 'x') ?? NaN, y: numberAt(offset, 'y') ?? NaN, width: numberAt(size, 'cx') ?? NaN, text: textOf(at(part, 'p:txBody')), kind: at(part, 'p:spPr', 'a:prstGeom')?.attributes['prst'] }
}

it('D04 plots leap day anchors on packed tracks in a native PowerPoint timeline and replays one insertion [cap:TC15]', () => {
  const file = blank(), before = file.save(), made = file.does(input), after = file.save(), deck = reopened(file.deck)
  expect(shape(deck, 'Plan').name).toBe('p:grpSp')
  const [a, b, c, d, e] = ['a', 'b', 'c', 'd', 'e'].map((id) => plotted(deck, 'item ' + id))
  expect([a?.kind, b?.kind, c?.kind, d?.kind, e?.kind]).toEqual(['rect', 'rightArrow', 'diamond', 'chevron', 'pentagon'])
  const first = plotted(deck, 'period 1'), second = plotted(deck, 'period 2'), third = plotted(deck, 'period 3')
  expect(second.text).toBe('29 févr')
  expect(a).toMatchObject({ x: first.x, width: 2 * first.width, text: 'Draft' })
  expect(b).toMatchObject({ x: third.x, width: 2 * first.width, y: a?.y })
  expect(d).toMatchObject({ x: second.x, width: first.width })
  const mark = plotted(deck, 'item c'), today = plotted(deck, 'today')
  expect(mark.y).toBeGreaterThan(a?.y ?? Infinity)
  expect(mark.x + mark.width / 2).toBe(second.x + second.width / 2)
  expect(today.x + today.width / 2).toBe(third.x + third.width / 2)
  expect(file.names(1)).not.toContain('Plan / item f')
  file.shared.takeBack(made)
  expect(file.save()).toEqual(before)
  file.shared.replay(made)
  expect(file.save()).toEqual(after)
})

it('D04 reopens hidden timeline tasks and replots the same identities after moving the calendar away and back [cap:TC15]', () => {
  const file = blank()
  file.does(input)
  const source = timelineOf(shape(reopened(file.deck), 'Plan'))
  expect(source).toEqual(schedule)
  const later = blank()
  later.does({ ...input, timeline: { ...source, start: '2028-12-01', end: '2029-01-31', scale: 'month', locale: 'en' } })
  const future = reopened(later.deck)
  expect(plotted(future, 'period 2').text).toBe('Jan 2029')
  expect(plotted(future, 'item f').text).toBe('Private forecast')
  expect(later.names(1)).not.toContain('Plan / item a')
  const back = blank()
  back.does({ ...input, timeline: { ...timelineOf(shape(future, 'Plan')), start, end, scale: 'day', locale: 'fr' } })
  expect(timelineOf(shape(reopened(back.deck), 'Plan'))).toEqual(schedule)
  expect(back.names(1)).toEqual(file.names(1))
  expect(plotted(back.deck, 'item c')).toEqual(plotted(file.deck, 'item c'))
})

it('D04 limits hidden timeline source to full copies and rejects corrupt or stripped metadata [cap:TC15]', () => {
  const file = blank(), made = file.does(input), full = asFile(file.deck), clean = writeDeck(file.deck, { copy: 'clean' }).bytes
  expect(partsWith(full, 'Private forecast')).toHaveLength(1)
  expect(partsWith(clean, 'Private forecast')).toEqual([])
  for (const role of ['viewer', 'commenter'] as const) {
    expect(partsWith(snapshotFor(file.deck, role), 'Private forecast')).toEqual([])
    expect(JSON.stringify(changeFor(made, role, file.deck))).not.toContain('Private forecast')
  }
  const broken = changedFile(full, (_, text) => text.replace('2028-02-29', '2028-02-31'))
  for (const bytes of [clean, broken]) {
    const { deck } = readDeck(bytes, 'copy')
    expect(timelineOf(shape(deck, 'Plan'))).toBeUndefined()
    expect(plotted(deck, 'item a').text).toBe('Draft')
  }
})

it('D04 refuses invalid schedules atomically and accepts a corrected timeline retry [cap:TC15]', () => {
  const file = blank(), before = file.save()
  for (const bad of [{ end: '2028-02-27' }, { today: '2027-02-29' }, { end: '2029-01-01' }, { anchors: [] },
    { anchors: [...schedule.anchors ?? [], ...schedule.anchors ?? []] }, { rows: [...schedule.rows, ...schedule.rows] },
    { rows: [{ id: 'row', label: 'A', items: [{ id: 'a', label: 'x', kind: 'bar', start: end, end: start }] }] },
  ]) expect(isRefusal(file.tries({ ...input, timeline: { ...schedule, ...bad } }))).toBe(true)
  for (const conflict of [{ text: 'text' }, { kind: 'rect' }, { position: { ...position, height: 2 } }, { position: { ...position, flipH: true } }]) {
    expect(isRefusal(file.tries({ ...input, ...conflict }))).toBe(true)
  }
  expect(file.save()).toEqual(before)
  file.does(input)
  expect(timelineOf(shape(file.deck, 'Plan'))).toEqual(schedule)
})

it('D04 clips week quarter and year cells to inclusive dates at the year boundary [cap:TC15]', () => {
  for (const scale of ['week', 'quarter', 'year'] as const) {
    const result = timeline({ ...schedule, start: '2023-12-30', end: '2024-01-02', scale })
    if (isRefusal(result)) throw new Error(result.message)
    expect(result.periods.map((p) => [p.left, p.right])).toEqual([[0, 0.5], [0.5, 1]])
    expect(result.items).toEqual([])
    expect(result.today).toBeUndefined()
  }
})
