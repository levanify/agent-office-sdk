import { readFile } from 'node:fs/promises'
import { isRefusal, OpenArtifact, type RawEdit } from '@office/core'
import { loadFonts, ParagraphCache } from '@office/draw'
import { expect, it } from 'vitest'
import type { Deck, DeckReader } from '../model/deck.ts'
import { deck, emptyDeck, layoutsOf, saveSnapshot } from '../public.ts'
import { foundIn, slideFindings, type Finding } from './deck-checks.ts'
import { draggedTo, type DragGround } from './dragged-to.ts'
import { stopsOf } from './guides.ts'
import { handlesOf } from './handles.ts'
import { cellAtPoint, choiceFor, shapeAtPoint, shapesWithin } from './hit-shape.ts'
import { chosenSpots } from './look.ts'
import { PageDrawings, type ShapeSpot, type SlidePage } from './page-drawings.ts'
import { Rehearsal } from './rehearsal.ts'
import { corners, dragging, noKeys, type Corner, type Held, type Keys, type Point } from './states/dragging.ts'

const folder = new URL('../../../draw/fonts/', import.meta.url), cache = new ParagraphCache(await loadFonts((file) => readFile(new URL(file, folder))))
class Desk {
  readonly file = new OpenArtifact<DeckReader, Deck>(deck, saveSnapshot(emptyDeck('Plan')))
  readonly pages = new PageDrawings(cache)
  #made = 0
  get deck(): DeckReader { return this.file.reader }
  readonly says = (...edits: readonly RawEdit[]): string | undefined => {
    const now = '2026-12-19T00:00:00.000Z', done = this.file.request(edits, { ids: { next: () => `h${(++this.#made).toString(36).padStart(8, '0')}` }, author: 'u_me', authorName: 'Ada', now, linked: () => undefined, upload: () => undefined }, { now, fresh: 'no' })
    return 'refusal' in done ? (isRefusal(done.refusal) ? done.refusal.message : 'refused') : undefined
  }
  page(pages = this.pages): SlidePage {
    const [entry] = this.deck.slides, page = entry === undefined ? undefined : pages.page(this.deck, entry)
    if (page === undefined) throw new Error('There is no slide')
    return page
  }
  named(name: string): ShapeSpot { const spot = this.page().spots.find((s) => s.name === name || s.kind === name); if (spot === undefined) throw new Error(`There is no ${name}`); return spot }
  drag(name: string, held: Held, from: Point, to: Point, keys: Partial<Keys> = {}): ReturnType<typeof draggedTo> {
    const page = this.page(), shapes = [this.named(name).id], spots = chosenSpots(page, { slide: page.entry.id, slides: [], shapes, cells: undefined })
    const ground: DragGround = { slide: page.entry.id, spots, stops: stopsOf(page, this.deck.size, new Set(shapes)), reach: 4, unit: { sign: 'cm', points: 72 / 2.54 } }
    return draggedTo(dragging.step(dragging.start({ held, from }), { ...noKeys, ...keys, to, slack: 1 }), ground)
  }
  shown(edits: readonly RawEdit[]): SlidePage {
    const { entry } = this.page(), after = new Rehearsal(this.deck, entry).after(edits), page = typeof after === 'string' ? undefined : this.pages.changed(after, entry)
    if (page === undefined) throw new Error(typeof after === 'string' ? after : 'There is no slide')
    return page
  }
}
function desk(): Desk {
  const made = new Desk(), layout = layoutsOf(made.deck).find((l) => l.type === 'blank')?.name ?? '', rect = (name: string, x: number, y: number, rotation = 0): RawEdit => ({ edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x, y, width: 100, height: 60, rotation }, name, text: name })
  expect(made.says({ edit: 'addSlide', layout, where: 'end' })).toBeUndefined()
  expect(made.says(rect('Plum', 100, 100), rect('Pear', 300, 140), rect('Turned', 500, 200, 30), rect('Inner', 600, 400), rect('Other', 720, 400), { edit: 'groupShapes', shapes: ['Slide 1/Inner', 'Slide 1/Other'], group: true })).toBeUndefined()
  return made
}
const drawing = (page: SlidePage): string => JSON.stringify(page.instructions), near = (a: Point, b: Point): boolean => Math.abs(a.x - b.x) < 0.02 && Math.abs(a.y - b.y) < 0.02
const opposite = (corner: Corner): Corner | undefined => corners[(corners.indexOf(corner) + 4) % 8]
const still = (spot: ShapeSpot, corner: Corner, centred: boolean): Point => { const { x, y, width, height } = spot.position; return centred ? { x: x + width / 2, y: y + height / 2 } : handlesOf([spot], 100).find(({ held }) => held.kind === 'size' && held.corner === opposite(corner))?.at ?? { x: Number.NaN, y: 0 } }

it('D12 shows while dragging exactly what is drawn when the mouse is let go', () => {
  const ways: readonly Held[] = [{ kind: 'move' }, { kind: 'turn' }, { kind: 'size', corner: 'se' }, { kind: 'size', corner: 'n' }]
  for (const name of ['Plum', 'Turned', 'Inner', 'group']) for (const held of ways) for (const [x, y] of [[33.3, -21.7], [-260, 12], [4, 190]] as const) {
    const made = desk(), { position: p } = made.named(name), from = { x: p.x + p.width / 2, y: p.y - 30 }, { edits } = made.drag(name, held, from, { x: from.x + x, y: from.y + y }, { free: true }), shown = drawing(made.shown(edits))
    expect(made.says(...edits)).toBeUndefined()
    const after = drawing(made.page())
    expect([name, held.kind, shown === after, after === drawing(made.page(new PageDrawings(cache)))]).toEqual([name, held.kind, true, true])
  }
})
it('D12 keeps the opposite corner still while a turned shape is sized, and the middle with Alt', () => {
  const made = desk(), before = made.named('Turned')
  for (const corner of corners) for (const centred of [false, true]) {
    const { edits } = made.drag('Turned', { kind: 'size', corner }, { x: 0, y: 0 }, { x: 14, y: 9 }, { centred }), after = made.shown(edits).spots.find((s) => s.id === before.id) ?? before
    expect([corner, centred, edits.length, near(still(before, corner, centred), still(after, corner, centred))]).toEqual([corner, centred, 1, true])
  }
})
it('D12 a shape snaps to the edges of others and to the middle of the slide, and not with the main key', () => {
  const made = desk(), drop = (to: Point, keys: Partial<Keys> = {}): unknown => made.drag('Plum', { kind: 'move' }, { x: 110, y: 110 }, to, keys).edits[0]
  expect(drop({ x: 307.5, y: 60 })).toMatchObject({ moveX: 200 })
  expect(drop({ x: 307.5, y: 60 }, { free: true })).toMatchObject({ moveX: 197.5 })
  expect(drop({ x: 442, y: 20 })).toMatchObject({ moveX: 330 })
  expect(drop({ x: 150, y: 113 }, { keep: true })).toMatchObject({ moveX: 40, moveY: 0 })
  expect(drop({ x: 151, y: 400 }, { centred: true, free: true })).toMatchObject({ edit: 'copyShapes' })
})
it('D12 a click takes the group first, then the shape in it, and a corner beside a turned shape is empty', () => {
  const made = desk(), page = made.page(), inner = made.named('Inner'), both = made.named('group').id
  expect(shapeAtPoint(page, { x: 650, y: 430 }, 0)?.id).toBe(inner.id)
  expect([choiceFor(page, inner, [], false), choiceFor(page, inner, [both], true)]).toEqual([both, inner.id])
  expect([shapeAtPoint(page, { x: 503, y: 203 }, 0)?.name, shapeAtPoint(page, { x: 550, y: 230 }, 0)?.name]).toEqual([undefined, 'Turned'])
  expect([shapesWithin(page, { x: 50, y: 50 }, { x: 420, y: 260 }, []).length, shapesWithin(page, { x: 50, y: 50 }, { x: 320, y: 260 }, []).length]).toEqual([2, 1])
})
it('D09 finds the cell under the mouse after a row has grown with its text', () => {
  const made = desk()
  expect(made.says({ edit: 'addTable', slide: 'Slide 1', position: { x: 100, y: 300, width: 300, height: 60 }, rows: 3, columns: 3, content: [['a', 'one\ntwo\nthree\nfour', 'c'], ['d', 'e', 'f'], ['g', 'h', 'i']] })).toBeUndefined()
  const spot = made.named('table'), cells = spot.drawn?.cells ?? []
  expect([cells.length, (cells[3]?.frame.y ?? 0) > 330]).toEqual([9, true])
  for (const cell of cells) expect(cellAtPoint(spot, { x: cell.frame.x + 3, y: cell.frame.y + cell.frame.height - 3 })).toBe(cell)
})
it('T12 finds words across runs of different looks and in groups, and the check names what is wrong', () => {
  const made = desk(), long = Array.from({ length: 9 }, () => 'a long line').join('\n'), count = (wanted: string, sameCase: boolean, whole: boolean): number => foundIn(made.deck, wanted, sameCase, whole).length
  expect(made.says({ edit: 'setText', at: 'Slide 1/Pear', text: long }, { edit: 'setText', at: 'Slide 1/Plum', text: 'Sales grew 12%' }, { edit: 'setTextStyle', at: 'Slide 1/Plum', style: { bold: true }, part: { from: 2, to: 8 } }, { edit: 'setPosition', shapes: ['Slide 1/Turned'], x: 1200 })).toBeUndefined()
  expect([count('sales GREW', false, false), count('sales', true, false), count('gre', false, true), count('inner', false, true)]).toEqual([1, 0, 0, 1])
  const work = slideFindings(made.deck, made.pages, [])
  let step = work.next()
  while (step.done !== true) step = work.next()
  const found: readonly Finding[] = step.value, of = (kind: string): readonly string[] => found.filter((f) => f.kind === kind).map((f) => f.title)
  expect([of('text'), of('outside'), of('source')]).toEqual([['Pear'], ['Turned'], ['Plum']])
})
