import { isRefusal } from '@office/core'
import { shapesOn, timelineOf, writeDeck } from '@office/deck'
import { at, checkPackage, numberAt, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, partsWith, reopened, TryDeck } from '../decks/try-deck.ts'

const start = '2028-02-28', end = '2028-03-02', date = { anchor: 'handoff' }
const guides = [
  { id: 'freeze', kind: 'shade', start: '2028-02-01', end: date },
  { id: 'release', kind: 'line', date },
  { id: 'phase', kind: 'bracket', start: '2028-01-30', end: date, label: 'Prep' },
  { id: 'review', kind: 'bracket', start: date, end: '2028-03-10', label: 'Ship' },
  { id: 'later', kind: 'bracket', start: '2028-04-01', end: '2028-05-01', label: 'Deferred scope' },
]
const data = {
  start, end, scale: 'day', anchors: [{ id: 'handoff', date: '2028-02-29' }], guides,
  rows: [{ id: 'build', label: 'Build', items: [{ id: 'a', kind: 'bar', label: 'Build', start, end }] }, { id: 'done', label: 'Review', items: [] }],
}
const input = { edit: 'addShape', kind: 'timeline', slide: 'Slide 1', name: 'Plan', position: { x: 50, y: 60, width: 790, height: 250 }, timeline: data }
function blank() {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return file
}
it('D04 clips timeline shading and bracket ticks at real endpoints and shares a milestone line across rows [cap:TC15]', () => {
  const file = blank(), before = file.save(), change = file.does(input), deck = reopened(file.deck)
  const drawn = shapesOn(deck.tree(deck.slides[0]?.path ?? '')), names = drawn.map((s) => s.name)
  const group = drawn.find((s) => s.name === 'Plan')
  if (group === undefined) throw new Error('Timeline missing')
  expect(timelineOf(group.element)).toEqual(data)
  const part = (name: string) => {
    const shape = drawn.find((s) => s.name === 'Plan / ' + name)
    if (shape === undefined) throw new Error('Missing ' + name)
    const position = at(shape.element, 'p:spPr', 'a:xfrm', 'a:off'), size = at(shape.element, 'p:spPr', 'a:xfrm', 'a:ext')
    return { x: numberAt(position, 'x') ?? NaN, y: numberAt(position, 'y') ?? NaN, w: numberAt(size, 'cx') ?? NaN, h: numberAt(size, 'cy') ?? NaN, text: textOf(at(shape.element, 'p:txBody')) }
  }
  const first = part('period 1'), second = part('period 2'), shade = part('shade freeze'), line = part('line release')
  const top = part('row build'), bottom = part('row done')
  expect([shade.x, shade.w, shade.y, shade.y + shade.h]).toEqual([first.x, 2 * first.w, top.y, bottom.y + bottom.h])
  expect([line.x + line.w / 2, line.y, line.y + line.h]).toEqual([second.x + second.w / 2, top.y, bottom.y + bottom.h])
  expect(names.indexOf('Plan / shade freeze')).toBeLessThan(names.indexOf('Plan / item a'))
  expect(names.indexOf('Plan / line release')).toBeGreaterThan(names.indexOf('Plan / item a'))
  expect(part('bracket phase')).toMatchObject({ text: 'Prep', x: first.x, w: shade.w })
  expect(part('bracket review').y).toBeGreaterThan(part('bracket phase').y)
  expect(part('bracket review start').x).toBe(second.x)
  const tick = part('bracket phase end')
  expect(tick.x + tick.w).toBe(second.x + second.w)
  for (const name of ['bracket phase start', 'bracket review end', 'bracket later']) expect(names).not.toContain('Plan / ' + name)
  expect(partsWith(writeDeck(file.deck, { copy: 'clean' }).bytes, 'Deferred scope')).toEqual([])
  expect(checkPackage(OfficePackage.open(asFile(deck)))).toEqual([])
  file.shared.takeBack(change)
  expect(file.save()).toEqual(before)
  file.shared.replay(change)
  expect(asFile(file.deck)).toEqual(asFile(deck))
})

it('D04 rejects unresolved offscreen and excessive timeline guides before a valid retry [cap:TC15]', () => {
  const file = blank(), before = file.save()
  for (const bad of [
    [{ id: 'm', kind: 'line', date: { anchor: 'missing' } }],
    [{ id: 's', kind: 'shade', start: '2030-01-02', end: '2030-01-01' }],
    [...guides, ...guides],
    Array.from({ length: 9 }, (_, i) => ({ id: 'b' + i, kind: 'bracket', label: 'Work', start, end })),
  ]) expect(isRefusal(file.tries({ ...input, timeline: { ...data, guides: bad } }))).toBe(true)
  expect(isRefusal(file.tries({ ...input, position: { ...input.position, height: 90 } }))).toBe(true)
  expect(file.save()).toEqual(before)
  file.does(input)
  expect(file.names(1)).toContain('Plan / line release')
})
