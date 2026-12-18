import type { Instruction, ParagraphCache } from '@office/draw'
import type { Element } from '@office/ooxml'
import { drawPage, type DrawnPage, type PlacedShape } from '../layout/draw-page.ts'
import type { DeckReader } from '../model/deck.ts'
import { surroundings } from '../model/inherit.ts'
import { isLocked } from '../model/locks.ts'
import { ownPosition } from '../model/moving.ts'
import type { Part } from '../model/parts.ts'
import { onSlide, type ShapePosition } from '../model/position.ts'
import { kindOfRelation, referencesIn, type Reference } from '../model/relations.ts'
import { shapesOn, textBodyOf, type ShapeKind } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'

export interface ShapeSpot {
  readonly id: string
  readonly kind: ShapeKind
  readonly name: string
  readonly position: ShapePosition
  readonly groups: readonly string[]
  readonly still: boolean
  readonly turns: boolean
  readonly sizes: boolean
  readonly writes: boolean
  readonly solid: boolean
  readonly drawn: PlacedShape | undefined
}
export interface SlidePage { readonly entry: SlideEntry; readonly drawn: DrawnPage; readonly spots: readonly ShapeSpot[]; readonly instructions: readonly Instruction[] }
interface Kept { readonly basis: readonly unknown[]; readonly page: SlidePage; readonly elements: ReadonlyMap<string, { readonly shape: Element; readonly groups: readonly Element[]; readonly placed: PlacedShape }> }

const apart: ReadonlySet<string> = new Set(['notesSlide', 'slide', 'comments'])
class PartsBehind {
  readonly #known = new WeakMap<Element, readonly Reference[]>()
  readonly #in = (tree: Element): readonly Reference[] => { const found = this.#known.get(tree) ?? referencesIn(tree); this.#known.set(tree, found); return found }
  readonly of = (part: Part | undefined): readonly Reference[] => (part === undefined ? [] : part.content.kind === 'tree' ? [...part.relations, ...this.#in(part.content.tree)] : part.relations)
}
function basisOf(deck: DeckReader, entry: SlideEntry, behind: PartsBehind): readonly unknown[] {
  const seen = new Map<string, Part | undefined>(), walk = (path: string, depth: number): void => {
    if (seen.has(path)) return
    const part = deck.part(path)
    seen.set(path, part)
    if (depth > 0) for (const r of behind.of(part)) if (!r.external && !apart.has(kindOfRelation(r.type)) && !(depth < 4 && kindOfRelation(r.type) === 'slideLayout')) walk(r.target, depth - 1)
  }
  walk(entry.path, 4)
  return [deck.tree(entry.path), deck.slides, deck.part(deck.main), ...[...seen].slice(1).flat()]
}
const alike = (a: readonly unknown[], b: readonly unknown[], from: number): boolean => a.length === b.length && a.every((x, i) => i < from || x === b[i])
const hasFill = (list: readonly Instruction[]): boolean => list.some((i) => i.kind === 'picture' || (i.kind === 'path' && i.fill !== undefined) || ((i.kind === 'group' || i.kind === 'clip') && hasFill(i.inside)))

function slidePage(deck: DeckReader, entry: SlideEntry, cache: ParagraphCache, behind: PartsBehind, before?: Kept): Kept | undefined {
  const around = surroundings(deck, entry.path), drawn = drawPage(deck, entry, cache, before === undefined ? undefined : (id, shape, groups) => { const known = before.elements.get(id); return known?.shape === shape && alike(known.groups, groups, 0) ? known.placed : undefined })
  if (around === undefined || drawn === undefined) return undefined
  const placed = new Map(drawn.shapes.map((s) => [s.id, s])), names = new Map<Element, string>(), elements = new Map<string, { readonly shape: Element; readonly groups: readonly Element[]; readonly placed: PlacedShape }>()
  const spots = shapesOn(around.slide).flatMap((s): readonly ShapeSpot[] => {
    names.set(s.element, s.id)
    const at = placed.get(s.id), own = ownPosition(around, s.element), position = at?.position ?? (own === undefined ? undefined : onSlide(own, s.groups))
    if (at !== undefined) elements.set(s.id, { shape: s.element, groups: s.groups, placed: at })
    if (position === undefined || s.hidden) return []
    const writes = textBodyOf(s.shown) !== undefined && s.kind !== 'kept' || s.kind === 'shape' || s.kind === 'text', framed = s.kind === 'table' || s.kind === 'chart'
    return [{ id: s.id, kind: s.kind, name: s.name, position, groups: s.groups.map((g) => names.get(g) ?? ''), still: s.kind === 'kept' || isLocked(s.element, 'noMove'), turns: !framed && !isLocked(s.element, 'noRot'), sizes: !isLocked(s.element, 'noResize'), writes: writes && !isLocked(s.element, 'noTextEdit'), solid: s.kind !== 'group' && (framed || s.kind === 'picture' || s.kind === 'kept' || at !== undefined && hasFill(at.instructions)), drawn: at }]
  })
  return { basis: basisOf(deck, entry, behind), elements, page: { entry, drawn, spots, instructions: [...drawn.background, ...drawn.behind.flatMap((s) => s.instructions), ...drawn.shapes.flatMap((s) => s.instructions)] } }
}
export class PageDrawings {
  readonly #cache: ParagraphCache
  readonly #kept = new Map<string, Kept>()
  readonly #behind = new PartsBehind()
  #drawn = 0
  constructor(cache: ParagraphCache) { this.#cache = cache }
  get drawn(): number { return this.#drawn }
  readonly forget = (): void => { this.#kept.clear() }
  readonly isReady = (deck: DeckReader, entry: SlideEntry): boolean => { const known = this.#kept.get(entry.id); return known !== undefined && alike(known.basis, basisOf(deck, entry, this.#behind), 0) }
  readonly page = (deck: DeckReader, entry: SlideEntry): SlidePage | undefined => {
    const known = this.#kept.get(entry.id), basis = known === undefined ? undefined : basisOf(deck, entry, this.#behind)
    if (known !== undefined && basis !== undefined && alike(known.basis, basis, 0)) return known.page
    const made = slidePage(deck, entry, this.#cache, this.#behind, known !== undefined && basis !== undefined && alike(known.basis, basis, 1) ? known : undefined)
    this.#drawn++
    if (made === undefined) this.#kept.delete(entry.id); else this.#kept.set(entry.id, made)
    if (this.#kept.size > mostKept) for (const id of [...this.#kept.keys()].slice(0, mostKept / 4)) if (id !== entry.id) this.#kept.delete(id)
    return made?.page
  }
  readonly changed = (deck: DeckReader, entry: SlideEntry): SlidePage | undefined => slidePage(deck, entry, this.#cache, this.#behind, this.#kept.get(entry.id))?.page
}
const mostKept = 60
