import { isRefusal } from '@office/core'
import { shapesOn, timelineOf } from '@office/deck'
import { timeline, type Timeline } from '@office/draw'
import { at, numberAt, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { reopened, TryDeck } from '../decks/try-deck.ts'

const calendar: Timeline = { start: '2028-01-01', end: '2028-09-30', scale: 'quarter', rows: [{ id: 'r', label: 'A', items: [{ id: 'sale', kind: 'bar', label: 'Sale', start: '2028-02-29', end: '2028-07-01' }] }] }
function plotted(source: Timeline) {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  file.does({ edit: 'addShape', slide: 'Slide 1', kind: 'timeline', timeline: source, position: { x: 20, y: 70, width: 698, height: 320 }, name: 'Work' })
  const deck = reopened(file.deck), shapes = shapesOn(deck.tree(deck.slides[0]?.path ?? ''))
  const part = (name: string) => {
    const shape = shapes.find((s) => s.name === 'Work' + name)
    if (shape === undefined) throw new Error('Missing ' + name)
    return shape.element
  }
  const periods = shapes.filter((s) => s.name.startsWith('Work / period '))
  return {
    labels: periods.map((s) => textOf(at(s.element, 'p:txBody'))),
    widths: periods.map((s) => (numberAt(at(s.element, 'p:spPr', 'a:xfrm', 'a:ext'), 'cx') ?? NaN) / 12_700),
    sale: at(part(' / item sale'), 'p:spPr', 'a:xfrm'),
    source: timelineOf(part('')),
  }
}

it('D04 aligns fiscal quarters to leap-year month boundaries without shifting the underlying tasks [cap:TC15]', () => {
  const plain = plotted(calendar), july = plotted({ ...calendar, fiscalStartMonth: 7 }), feb = plotted({ ...calendar, fiscalStartMonth: 2 })
  expect(plain.labels).toEqual(['Q1 2028', 'Q2 2028', 'Q3 2028'])
  expect(july.labels).toEqual(['Q3 FY 2028', 'Q4 FY 2028', 'Q1 FY 2029'])
  expect(july.widths).toEqual([182, 182, 184])
  expect(feb.labels).toEqual(['Q4 FY 2028', 'Q1 FY 2029', 'Q2 FY 2029', 'Q3 FY 2029'])
  expect(feb.widths).toEqual([62, 180, 184, 122])
  expect(feb.source?.fiscalStartMonth).toBe(2)
  expect(feb.sale).toEqual(plain.sale)
  expect(july.sale).toEqual(plain.sale)
})

it('D04 distinguishes an explicit January fiscal year from calendar headings and clips at July [cap:TC15]', () => {
  const source: Timeline = { ...calendar, scale: 'year' }
  expect(plotted({ ...source, fiscalStartMonth: 1 }).labels).toEqual(['FY 2028'])
  const july = plotted({ ...source, fiscalStartMonth: 7 })
  expect(july.labels).toEqual(['FY 2028', 'FY 2029'])
  expect(july.widths).toEqual([364, 184])
  expect(plotted(source).labels).toEqual(['2028'])
})

it('D04 refuses impossible calendar and fiscal dates at the public planner boundary [cap:TC15]', () => {
  for (const invalid of [{ start: '2028-02-30' }, { today: '2027-02-29' }, { end: 'bad' }, { fiscalStartMonth: 0 }, { fiscalStartMonth: 13 }, { fiscalStartMonth: 1.5 }]) {
    expect(timeline({ ...calendar, ...invalid })).toHaveProperty('refused', 'invalid')
  }
  expect(isRefusal(timeline(calendar))).toBe(false)
})
