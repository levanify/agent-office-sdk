import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { saveSnapshot } from '@office/deck'
import { asFile, filled, reopened, TryDeck, type Asked } from './try-deck.ts'
import { withoutTheFirst } from './two-authors.ts'

const mixed = filled()
mixed.does(
  { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Last' },
  { edit: 'addSlide', layout: 'Title Only', where: 'start', title: 'First' },
)
mixed.does(
  { edit: 'moveSlides', slides: ['Slide 4', 'Slide 2'], where: 'start' },
  { edit: 'moveSlides', slides: ['Slide 5'], where: { after: 'Slide 2' } },
)
const bytes = mixed.save(),
  onTheSlide = filled().save(),
  two = ['Slide 1', 'Slide 2'],
  add: Asked = { edit: 'addSlide', layout: 'Title Only', title: 'New' }
const slides: readonly Asked[] = [
  ...[1, 2, 3, 5].flatMap((n): readonly Asked[] => [
    { edit: 'moveSlides', slides: [`Slide ${n}`], where: 'start' },
    { edit: 'deleteSlides', slides: [`Slide ${n}`] },
    { ...add, where: { after: `Slide ${n}` } },
  ]),
  { edit: 'moveSlides', slides: ['Slide 1'], where: 'end' },
  { edit: 'moveSlides', slides: two, where: 'end' },
  { edit: 'moveSlides', slides: ['Slide 4', 'Slide 2'], where: 'start' },
  { edit: 'deleteSlides', slides: two },
  { edit: 'deleteSlides', slides: two.toReversed() },
  { ...add, where: 'start' },
  { edit: 'duplicateSlide', slide: 'Slide 2' },
  { edit: 'setSlide', slide: 'Slide 2', section: 'A' },
]
const shape = (name: string): string => `Slide 3/${name}`,
  top = ['Title 1', 'Group 5', 'Chart 6'].map(shape)
const shapes: readonly Asked[] = [
  ...top.flatMap((at): readonly Asked[] => [
    { edit: 'arrangeShapes', shapes: [at], order: 'front' },
    { edit: 'arrangeShapes', shapes: [at], order: 'back' },
    { edit: 'deleteShapes', shapes: [at] },
    { edit: 'copyShapes', shapes: [at], to: 'Slide 3' },
  ]),
  { edit: 'deleteShapes', shapes: top.slice(0, 2) },
  { edit: 'deleteShapes', shapes: [shape('Oval 2')] },
  { edit: 'arrangeShapes', shapes: [shape('Oval 2')], order: 'front' },
  { edit: 'arrangeShapes', shapes: [shape('Group 5')], order: 'forward' },
  { edit: 'groupShapes', shapes: [shape('Group 5')], group: false },
  { edit: 'groupShapes', shapes: [shape('Group 5'), shape('TextBox 4')], group: true },
  { edit: 'addShape', slide: 'Slide 3', kind: 'rect', position: { x: 1, y: 1, width: 50, height: 50 }, text: 'New' },
]
const unlike = (
  start: Uint8Array,
  edits: readonly Asked[],
  name: string,
): { readonly compared: number; readonly wrong: readonly string[] } => {
  const pairs = edits.flatMap((first) =>
    edits.flatMap((since) => {
      const both = withoutTheFirst(
        start,
        first,
        () => since,
        () => undefined,
        { names: [`${name}1`, `${name}2`] },
      )
      return both === undefined ? [] : [{ said: JSON.stringify([first, since]), ...both }]
    }),
  )
  return {
    compared: pairs.length,
    wrong: pairs
      .filter(({ left, alone }) => isRefusal(alone) || Buffer.compare(asFile(left), asFile(alone)) !== 0)
      .map(({ said }) => said),
  }
}

describe('taking back the first of two changes to an order', () => {
  for (const name of ['a', 'zz']) {
    it(`E08 leaves the slides as the second alone gives them, or says that the second depends on it, with new ids like ${name}`, () => {
      const { compared, wrong } = unlike(bytes, slides, name)
      expect(wrong).toEqual([])
      expect(compared).toBeGreaterThan(100)
    }, 120_000)
    it(`E08 leaves the shapes as the second alone gives them, or says that the second depends on it, with new ids like ${name}`, () => {
      const { compared, wrong } = unlike(onTheSlide, shapes, name)
      expect(wrong).toEqual([])
      expect(compared).toBeGreaterThan(100)
    }, 120_000)
  }
})
describe('a copy whose original its author changes before others hear of it', () => {
  const uploaded = saveSnapshot(reopened(filled().deck)),
    chart = 'Slide 3/Chart 6',
    data = { labels: ['x'], series: [{ name: 'S', values: [1] }] }
  const cases: readonly (readonly [string, Asked, Asked])[] = [
    [
      'a slide and its notes',
      { edit: 'duplicateSlide', slide: 'Slide 1' },
      { edit: 'setNotes', slide: 'Slide 1', text: 'Something else' },
    ],
    ['a slide and its chart', { edit: 'duplicateSlide', slide: 'Slide 3' }, { edit: 'setChartData', chart, data }],
    ['a chart', { edit: 'copyShapes', shapes: [chart], to: 'Slide 2' }, { edit: 'setChartData', chart, data }],
  ]
  it('E08 leaves the same file when a copy and a change of its original are taken back and done again [cap:CMD-DECK-DUPLICATE-SLIDE]', () => {
    const unlike = cases.flatMap(([name, copy, change]) => {
      const file = new TryDeck(uploaded),
        copied = file.does(copy),
        changed = file.does(change),
        after = file.save()
      for (const done of [changed, copied]) file.shared.takeBack(done)
      for (const done of [copied, changed]) file.shared.replay(done)
      return Buffer.compare(file.save(), after) === 0 ? [] : [name]
    })
    expect(unlike).toEqual([])
  })
})
