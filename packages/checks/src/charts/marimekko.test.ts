import { readDeck, shapesOn } from '@office/deck'
import { at, numberAt, textOf, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const position = { x: 40, y: 110, width: 880, height: 350 }
const input = { slide: 'Slide 1', name: 'Regions', position, mode: 'percent', series: ['One', 'Two', 'Three'], columns: ['East', 'West', 'South'].map((label) => ({ label, width: 1, values: [1, 1, 1] })) }
function firstSlide(file: Uint8Array) {
  const { deck } = readDeck(file, 'Mix')
  const slide = deck.tree(deck.slides[0]?.path ?? '')
  if (slide === undefined) throw new Error('Missing first slide')
  return slide
}
function partsOf(file: Uint8Array) {
  const shapes = shapesOn(firstSlide(file))
  return (name: string) => {
    const part = shapes.find((s) => s.name === 'Regions / ' + name)?.element
    if (part === undefined) throw new Error('Missing ' + name)
    const offset = at(part, 'p:spPr', 'a:xfrm', 'a:off'), size = at(part, 'p:spPr', 'a:xfrm', 'a:ext')
    const left = numberAt(offset, 'x') ?? NaN, top = numberAt(offset, 'y') ?? NaN
    return { left, top, right: left + (numberAt(size, 'cx') ?? NaN), bottom: top + (numberAt(size, 'cy') ?? NaN), text: textOf(at(part, 'p:txBody')) }
  }
}

it('D04 joins all native Marimekko edges exactly after reopening thirds in both orientations [cap:TC07]', () => {
  for (const horizontal of [false, true]) {
    const work = chartIn.deck(), original = work.says(), made = work.run('addMekko', { ...input, horizontal })
    const part = partsOf(work.again().file())
    for (const i of [1, 2]) {
      const stack = part('segment ' + i + '.1'), next = part('segment ' + (i + 1) + '.1')
      expect.soft(horizontal ? stack.bottom : stack.right).toBe(horizontal ? next.top : next.left)
      const lower = part('segment 1.' + i), upper = part('segment 1.' + (i + 1))
      expect.soft(horizontal ? lower.right : lower.top).toBe(horizontal ? upper.left : upper.bottom)
    }
    expect(made.undo()).toBeUndefined()
    expect(work.again().says()).toEqual(original)
    expect(writeXml(firstSlide(work.file())).includes('Regions /')).toBe(false)
  }
})

it('D04 refuses mixed Marimekko width bases before insertion and accepts an explicit retry [cap:TC07]', () => {
  const work = chartIn.deck(), before = writeXml(firstSlide(work.file())), first = { label: 'East', values: [30, 10], width: 5 }, last = { label: 'West', values: [10, 50] }
  const request = { ...input, series: ['Base', 'New'], columns: [first, last] }
  expect(work.ask('addMekko', request)).toHaveProperty('refused', 'invalid')
  expect(writeXml(firstSlide(work.file())) === before).toBe(true)
  work.run('addMekko', { ...request, columns: [first, { ...last, width: 5 }] })
  const part = partsOf(work.file())
  expect(part('width 1').text).toBe('East · 50%')
  expect(part('width 2').text).toBe('West · 50%')
  expect(part('segment 1.1').text).toBe('75%')
})
