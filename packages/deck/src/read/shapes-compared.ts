import { everyElement, isElement, withChildren, type Element } from '@office/ooxml'
import type { DeckChange } from '../model/changes.ts'
import type { ShapeId, SlideId } from '../model/ids.ts'
import { keptXml } from '../model/parts.ts'
import { putPiece, putSlidePiece, readPiece, readSlidePiece, slidePieces, type ShapePiece } from '../model/pieces.ts'
import { kindOfRelation, referencesIn } from '../model/relations.ts'
import { idOfShape, isShape, mapTree, shapeElements, treeRoot } from '../model/shape-tree.ts'

export type Compared = readonly DeckChange[] | 'too much'
const pieces: readonly ShapePiece[] = ['about', 'position', 'look', 'text', 'picture', 'table'], ofPictures: ReadonlySet<string> = new Set(['a:blip', 'a:srcRect', 'a:stretch', 'a:tile'])
export const goesAlone = (tree: Element): boolean => [...everyElement(tree)].every((e) => !ofPictures.has(e.name)) && referencesIn(tree).every((r) => r.external || kindOfRelation(r.type) === 'slide')
function sameTree(a: Element, b: Element): boolean {
  if (a === b) return true
  const names = Object.keys(a.attributes)
  if (a.name !== b.name || a.children.length !== b.children.length || names.length !== Object.keys(b.attributes).length || names.some((n) => a.attributes[n] !== b.attributes[n])) return false
  return a.children.every((c, i) => { const d = b.children[i]; return d !== undefined && (isElement(c) ? isElement(d) && sameTree(c, d) : c === d) })
}
const withoutShapes = (e: Element): Element => withChildren(e, e.children.filter((c) => !isElement(c) || !isShape(c)))
const named = (parent: Element): ReadonlyMap<ShapeId, Element> | undefined => { const all = shapeElements(parent).map((e) => [idOfShape(e), e] as const), known = new Map(all.flatMap(([id, e]) => (id === undefined ? [] : [[id, e] as const]))); return known.size === all.length ? known : undefined }

class SlideCompared {
  readonly #slide: SlideId
  readonly #gone: DeckChange[] = []
  readonly #come: DeckChange[] = []
  #tooMuch = false
  constructor(slide: SlideId) { this.#slide = slide }
  get found(): Compared { return this.#tooMuch ? 'too much' : [...this.#gone, ...this.#come] }
  #send(change: DeckChange, tree: Element): void { if (goesAlone(tree)) this.#come.push(change); else this.#tooMuch = true }

  within(before: Element, after: Element, group: ShapeId | undefined): void {
    const was = named(before), now = named(after), slide = this.#slide
    if (was === undefined || now === undefined) { this.#tooMuch = true; return }
    const stays = [...was.keys()].filter((id) => now.get(id)?.name === was.get(id)?.name), order = [...stays]
    for (const shape of was.keys()) if (!stays.includes(shape)) this.#gone.push({ kind: 'removeShape', slide, shape })
    let last: ShapeId | undefined
    for (const [id, e] of now) {
      const old = stays.includes(id) ? was.get(id) : undefined, spot = last === undefined ? 0 : order.indexOf(last) + 1, seat = { group, after: last, before: order[spot] === id ? undefined : order[spot] ?? 'end' } as const
      if (old === undefined) { this.#send({ kind: 'addShape', slide, ...seat, xml: keptXml(e) }, e); order.splice(spot, 0, id) } else {
        if (order[spot] !== id) { this.#come.push({ kind: 'moveShape', slide, shape: id, ...seat }); order.splice(order.indexOf(id), 1); order.splice(last === undefined ? 0 : order.indexOf(last) + 1, 0, id) }
        this.#shape(id, old, e)
      }
      last = id
    }
  }
  #shape(shape: ShapeId, before: Element, after: Element): void {
    if (sameTree(before, after)) return
    const isGroup = after.name === 'p:grpSp', wanted = isGroup ? withoutShapes(after) : after, changes: { readonly change: DeckChange; readonly tree: Element }[] = []
    let now = isGroup ? withoutShapes(before) : before
    for (const piece of pieces) {
      const tree = readPiece(wanted, piece)
      if (sameTree(readPiece(now, piece), tree)) continue
      now = putPiece(now, piece, tree)
      changes.push({ change: { kind: 'shapePiece', slide: this.#slide, shape, piece, xml: keptXml(tree) }, tree })
    }
    if (sameTree(now, wanted)) for (const { change, tree } of changes) this.#send(change, tree)
    else if (isGroup) this.#tooMuch = true
    else { const tree = readPiece(after, 'all'); this.#send({ kind: 'shapePiece', slide: this.#slide, shape, piece: 'all', xml: keptXml(tree) }, tree) }
    if (isGroup) this.within(before, after, shape)
  }
  around(before: Element, after: Element): void {
    const bare = (slide: Element): Element => mapTree(slide, withoutShapes), wanted = bare(after)
    let now = bare(before)
    for (const piece of slidePieces) {
      const tree = readSlidePiece(wanted, piece)
      if (sameTree(readSlidePiece(now, piece), tree)) continue
      now = putSlidePiece(now, piece, tree)
      this.#send({ kind: 'slidePiece', slide: this.#slide, piece, xml: keptXml(tree) }, tree)
    }
    if (!sameTree(now, wanted)) this.#tooMuch = true
  }
}
export function slideCompared(slide: SlideId, before: Element, after: Element): Compared {
  const compared = new SlideCompared(slide), was = treeRoot(before), now = treeRoot(after)
  if (was === undefined || now === undefined) return 'too much'
  compared.around(before, after)
  compared.within(was, now, undefined)
  return compared.found
}
