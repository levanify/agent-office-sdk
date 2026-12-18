import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { everyElement } from '@office/ooxml'
import { readDeck, saveSnapshot, type DeckReader, type ShapeView } from '@office/deck'
import { withSlide } from './known-decks.ts'
import { asFile, filled, TryDeck, type Asked } from './try-deck.ts'
import { bothOrders, type Both } from './two-authors.ts'

const start = filled().save(), place = (x: number) => ({ x, y: 40, width: 80, height: 60 })
const ends = (ann: readonly Asked[] | Asked, ben: readonly Asked[] | Asked, from = start): Both => { const list = (x: readonly Asked[] | Asked): readonly Asked[] => ('edit' in x ? [x] : x), both = bothOrders(from, list(ann), list(ben)); if (isRefusal(both)) throw new Error(both.message); return both }
const decks = (both: Both): readonly DeckReader[] => both.ended.flatMap((e) => (isRefusal(e) ? [] : [e]))
const numbers = (deck: DeckReader, slide: number): readonly string[] => [...everyElement(deck.tree(deck.slides[slide - 1]?.path ?? '') ?? { name: '', attributes: {}, children: [] })].flatMap((e) => (e.name === 'p:cNvPr' ? [e.attributes['id'] ?? ''] : []))
const add = (x: number, text: string, kind = 'rect'): Asked => ({ edit: 'addShape', slide: 'Slide 2', kind, position: place(x), text })

describe('two people who have not seen each other', () => {
  it('D08 gives shapes that two people add at once different numbers, and one order', () => {
    const both = ends(add(40, 'Blue'), add(140, 'Red'))
    expect([both.clash, both.same]).toEqual([false, true])
    for (const deck of decks(both)) expect(new Set(numbers(deck, 2)).size).toBe(numbers(deck, 2).length)
  })
  it('D08 puts several new shapes of each in one order', () => {
    for (let turn = 0; turn < 6; turn++) {
      const from = new TryDeck(start, { names: `x${turn}` }).save(), both = ends([add(1, 'a'), { edit: 'addPicture', at: 'Slide 2', upload: 'u_logo', description: 'a' }, add(3, 'c')], [add(4, 'd', 'ellipse'), { edit: 'addTable', slide: 'Slide 2', position: { x: 1, y: 1, width: 300 }, content: [['a']] }, { edit: 'copyShapes', shapes: ['Slide 2/Title 1'], to: 'Slide 2' }], from)
      expect([turn, both.clash, both.same]).toEqual([turn, false, true])
    }
    const chart = ends({ edit: 'addChart', on: 'Slide 2', kind: 'column', title: 'T', data: { labels: ['x'], series: [{ name: 'S', values: [1] }] } }, [add(1, 'a'), add(2, 'b')])
    expect(chart.clash || chart.same).toBe(true)
  })
  it('D08 notices a shape that is put over or under one which somebody moves or deletes', () => {
    const top = 'Slide 2/Picture 3'
    for (const other of [{ edit: 'deleteShapes', shapes: [top] }, { edit: 'arrangeShapes', shapes: [top], order: 'back' }]) expect([other.edit, ends(add(1, 'a'), other).clash]).toEqual([other.edit, true])
    expect(ends({ edit: 'arrangeShapes', shapes: ['Slide 2/Title 1'], order: 'forward' }, { edit: 'arrangeShapes', shapes: ['Slide 2/Table 2'], order: 'front' }).clash).toBe(true)
  })
  it('D08 lets one add a shape while the other deletes or changes another one', () => {
    for (const other of [{ edit: 'deleteShapes', shapes: ['Slide 2/Table 2'] }, { edit: 'setText', at: 'Slide 2/Title 1', text: 'x' }, { edit: 'setPosition', shapes: ['Slide 2/Picture 3'], moveX: 5 }]) { const both = ends(add(1, 'a'), other); expect([other.edit, both.clash, both.same]).toEqual([other.edit, false, true]) }
  })
  it('D08 notices that a group is deleted while somebody changes a shape in it', () => {
    const gone: Asked = { edit: 'deleteShapes', shapes: ['Slide 3/Group 5'] }
    for (const other of [{ edit: 'setText', at: 'Slide 3/Rectangle 3', text: 'GREEN' }, { edit: 'setPosition', shapes: ['Slide 3/Rectangle 3'], moveX: 5 }, { edit: 'setShapeStyle', shapes: ['Slide 3/Oval 2'], look: { fill: '#336699' } }, { edit: 'groupShapes', shapes: ['Slide 3/Group 5'], group: false }]) expect([other.edit, ends(gone, other).clash, ends(other, gone).clash]).toEqual([other.edit, true, true])
  })
  it('D06 notices two moves of slides of which one goes next to the other', () => {
    expect(ends({ edit: 'moveSlides', slides: ['Slide 1'], where: { after: 'Slide 2' } }, { edit: 'moveSlides', slides: ['Slide 2'], where: { after: 'Slide 3' } }).clash).toBe(true)
  })
  it('D06 ends in one order when two people move, add or copy slides, or one is asked', () => {
    const one = 'Slide 1', moves: readonly Asked[] = [
      { edit: 'moveSlides', slides: [one], where: 'end' }, { edit: 'moveSlides', slides: ['Slide 2'], where: 'start' }, { edit: 'moveSlides', slides: ['Slide 3'], where: { after: one } }, { edit: 'moveSlides', slides: ['Slide 3', one], where: 'start' }, { edit: 'deleteSlides', slides: ['Slide 2'] }, { edit: 'deleteSlides', slides: ['Slide 3'] },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'a' }, { edit: 'addSlide', layout: 'Title Only', where: { after: one }, title: 'b' }, { edit: 'addSlide', layout: 'Title Only', where: 'start' }, { edit: 'duplicateSlide', slide: one }, { edit: 'duplicateSlide', slide: 'Slide 3' }, { edit: 'setSlide', slide: 'Slide 2', section: 'A' }, { edit: 'setSlide', slide: one, hidden: true },
    ]
    const wrong = moves.flatMap((a, i) => moves.slice(i).flatMap((b) => { const both = ends(a, b); return both.clash || both.same ? [] : [[a, b]] }))
    expect(wrong).toEqual([])
    const often = moves.flatMap((a) => moves.map((b) => ends(a, b))).filter((b) => !b.clash).length
    expect(often).toBeGreaterThan(40)
  }, 60_000)
  it('D06 copies a slide with the notes and the chart that its author saw, or notices that they changed', () => {
    const copied: Asked = { edit: 'duplicateSlide', slide: 'Slide 1' }, chart: Asked = { edit: 'duplicateSlide', slide: 'Slide 3' }
    for (const [a, b] of [[copied, { edit: 'setNotes', slide: 'Slide 1', text: 'new' }], [chart, { edit: 'setChartData', chart: 'Slide 3/Chart 6', data: { labels: ['x'], series: [{ name: 'S', values: [1] }] } }], [{ edit: 'copyShapes', shapes: ['Slide 3/Chart 6'], to: 'Slide 2' }, { edit: 'setChartData', chart: 'Slide 3/Chart 6', data: { labels: ['x'], series: [{ name: 'S', values: [1] }] } }]] as const) { const both = ends(a, b); expect([b.edit, both.clash || both.same]).toEqual([b.edit, true]) }
    const both = ends(copied, { edit: 'setNotes', slide: 'Slide 2', text: 'new' })
    expect([both.clash, both.same]).toEqual([false, true])
  })
  it('D08 asks the second of two people who add the same box of the layout', () => {
    expect(ends({ edit: 'setFooter', slides: ['Slide 2'], text: 'a' }, { edit: 'setFooter', slides: ['Slide 2'], text: 'b' }).clash).toBe(true)
  })
})
describe('shapes that are copied together', () => {
  it('D08 keeps a connector between the copies of the shapes that it joined', () => {
    const before = new TryDeck(start)
    before.does(add(100, 'A'), add(300, 'B'))
    const number = (shape: ShapeView | undefined): string => { for (const e of everyElement(shape?.element ?? { name: '', attributes: {}, children: [] })) if (e.name === 'p:cNvPr') return e.attributes['id'] ?? ''; return '' }, [from, to] = before.shapes(2).slice(-2).map(number)
    const line = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="900" name="Line"/><p:cNvCxnSpPr><a:stCxn id="${from}" idx="3"/><a:endCxn id="${to}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="2286000" y="889000"/><a:ext cx="1524000" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`
    const file = new TryDeck(saveSnapshot(readDeck(withSlide(asFile(before.deck), 2, (xml) => xml.replace('</p:spTree>', `${line}</p:spTree>`))).deck), { names: 'u' }), [a, b, c] = file.shapes(2).slice(-3).map((s) => s.id)
    const ties = (shape: ShapeView | undefined): readonly string[] => [...everyElement(shape?.element ?? { name: '', attributes: {}, children: [] })].flatMap((e) => (e.name === 'a:stCxn' || e.name === 'a:endCxn' ? [`${e.attributes['id']}/${e.attributes['idx']}`] : []))
    for (const slide of [2, 3]) {
      file.does({ edit: 'copyShapes', shapes: [a, b, c], to: `Slide ${slide}` })
      const [first, second, copy] = file.shapes(slide).slice(-3)
      expect(ties(copy)).toEqual([`${number(first)}/3`, `${number(second)}/1`])
    }
    file.does({ edit: 'copyShapes', shapes: [a, c], to: 'Slide 3' })
    expect(ties(file.shapes(3).at(-1))).toEqual([`${number(file.shapes(3).at(-2))}/3`])
  })
})
