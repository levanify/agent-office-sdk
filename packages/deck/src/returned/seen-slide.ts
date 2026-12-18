import { at, child, elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import { paletteOf, type Palette } from '../model/colour.ts'
import type { DeckReader } from '../model/deck.ts'
import type { ShapeId } from '../model/ids.ts'
import { surroundings, type Surroundings } from '../model/inherit.ts'
import { ownPosition } from '../model/moving.ts'
import { onSlide, type ShapePosition } from '../model/position.ts'
import { everyShape, numberOfShape, type Seated } from '../model/shape-tree.ts'
import { placeholderOf, shapesOn, textBodyOf, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { bodyText } from '../model/text-body.ts'
import type { Listed } from './matched-lists.ts'
import { wordsIn, type Program } from './saving-program.ts'

export interface SeenShape { readonly id: ShapeId; readonly number: string; readonly view: ShapeView; readonly place: ShapePosition | undefined; readonly listed: Listed }
export interface SeenSlide { readonly entry: SlideEntry; readonly tree: Element; readonly around: Surroundings; readonly palette: Palette; readonly shapes: readonly SeenShape[]; readonly listed: Listed }
export interface Looking { readonly deck: DeckReader; readonly program: Program; readonly markOf: (target: string) => string; readonly treeOf: (target: string) => Element | undefined; readonly inOurTerms: (tree: Element) => Element }

const pictureIn = (shape: Element): string | undefined => { for (const e of everyElement(shape)) if (e.name === 'a:blip') return e.attributes['r:embed'] ?? e.attributes['r:link']; return undefined }
const kindFor = (view: ShapeView, { keepsItAll }: Program): string => (view.kind === 'text' || view.kind === 'line' ? 'shape' : view.kind === 'kept' && !keepsItAll ? 'any' : view.kind)
export function wordsOfShape(view: ShapeView, markOf: (target: string) => string, treeOf: (target: string) => Element | undefined): string {
  if (view.kind === 'picture') { const picture = pictureIn(view.shown); return picture === undefined ? '' : `picture ${markOf(picture.split('|')[2] ?? '')}` }
  if (view.kind === 'chart') { const target = chartTarget(view.shown), chart = target === undefined ? undefined : treeOf(target); return chart === undefined ? '' : `chart ${[...everyElement(chart)].flatMap((e) => (e.name === 'c:v' ? [textOf(e)] : [])).join(' ')}` }
  if (view.kind === 'table') return [...everyElement(view.shown)].flatMap((e) => (e.name === 'a:txBody' ? [bodyText(e)] : [])).join('\t')
  if (view.kind === 'group') return everyInside(view.shown).map((e) => bodyText(textBodyOf(e))).join('\n').trim()
  return bodyText(textBodyOf(view.shown)).trim()
}
const everyInside = (group: Element): readonly Element[] => elementsOf(group).flatMap((e) => (e.name === 'p:grpSp' ? everyInside(e) : [e]))
const chartTarget = (shown: Element): string | undefined => { const data = at(shown, 'a:graphic', 'a:graphicData'), chart = data === undefined ? undefined : elementsOf(data).find((e) => e.name.endsWith(':chart')); return chart?.attributes['r:id']?.split('|')[2] }

class Nearly {
  readonly #known: readonly number[]
  constructor(known: readonly number[]) { this.#known = [...new Set(known)].sort((a, b) => a - b) }
  readonly of = (n: number): string => {
    let low = 0, high = this.#known.length
    while (low < high) { const middle = (low + high) >> 1; if ((this.#known[middle] ?? 0) < n) low = middle + 1; else high = middle }
    const near = [this.#known[low - 1], this.#known[low]].flatMap((k) => (k === undefined || Math.abs(k - n) > 0.1 ? [] : [k])).sort((a, b) => Math.abs(a - n) - Math.abs(b - n))[0]
    return (near ?? n).toFixed(3)
  }
}
const numbersOf = (places: readonly (ShapePosition | undefined)[]): readonly number[] => places.flatMap((p) => (p === undefined ? [] : [p.x, p.y, p.width, p.height]))
const feet: ReadonlySet<string> = new Set(['dt', 'ftr', 'sldNum', 'hdr'])
export const isFooter = (shape: Element): boolean => { const holder = placeholderOf(shape); return holder !== undefined && feet.has(holder.attributes['type'] ?? '') }
export function seenSlide(looking: Looking, entry: SlideEntry, like?: SeenSlide): SeenSlide | undefined {
  const { deck, program, markOf, treeOf, inOurTerms } = looking, around = surroundings(deck, entry.path)
  if (around === undefined) return undefined
  const tree = inOurTerms(around.slide), views = shapesOn(tree), seats = new Map(everyShape(tree).map((s) => [s.id, s])), placed = views.map((v) => placeOn(around, v, seats.get(v.id))), nearly = new Nearly(numbersOf(like === undefined ? placed : like.shapes.map((s) => s.place)))
  const shapes = views.map((view, i): SeenShape => {
    const place = placed[i], text = wordsOfShape(view, markOf, treeOf), kind = kindFor(view, program), number = numberOfShape(view.element), geometry = child(child(view.shown, 'p:spPr'), 'a:prstGeom')?.attributes['prst'] ?? 'rect'
    const at = place === undefined ? [] : [`x${nearly.of(place.x)}`, `y${nearly.of(place.y)}`, `w${nearly.of(place.width)}`, ...(kind === 'table' ? [] : [`h${nearly.of(place.height)}`])], named = /^PlaceHolder \d+$/.test(view.name) ? [] : [`name ${view.name}`]
    return { id: view.id, number, view, place, listed: { id: number, name: named.length === 0 || view.name === '' ? undefined : view.name, kind, text, print: JSON.stringify([text, geometry, at.slice(0, 3)]), words: [`kind ${kind} ${geometry}`, ...named, ...at, ...(kind === 'picture' ? [text] : wordsIn(text).slice(0, 400))] } }
  })
  const says = shapes.filter((s) => s.view.seat.group === undefined).map((s) => [s.listed.kind, s.listed.text]), words = shapes.flatMap((s) => (s.listed.kind === 'picture' ? [s.listed.text] : wordsIn(s.listed.text))), layout = child(around.layout, 'p:cSld')?.attributes['name'] ?? ''
  return { entry, tree, around, palette: paletteOf(around), shapes, listed: { id: entry.number === undefined ? undefined : String(entry.number), kind: 'slide', text: words.join(' '), print: JSON.stringify(says), words: [`layout ${layout}`, ...shapes.map((s) => `has ${s.listed.kind}`), ...words] } }
}
function placeOn(around: Surroundings, view: ShapeView, seat: Seated | undefined): ShapePosition | undefined {
  const own = ownPosition(around, view.shown)
  return own === undefined ? undefined : onSlide(own, seat?.groups ?? [])
}
