import type { Asked, Place } from '@office/core'
import type { Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { BlockId } from '../model/ids.ts'
import type { Making } from '../model/making.ts'
import { notesSeat, type NotesSeat } from '../model/notes.ts'
import type { RunFormat } from '../model/run-format.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import { shownAt } from '../read/places.ts'

export interface Ask { readonly place: Place; readonly why: string }
interface SeenLook { readonly paragraph: Element; readonly inside: StyleLayers; readonly look: RunFormat }
export class Findings {
  readonly #mine: DocReader
  readonly #asks = new Map<string, Asked>()
  readonly #notes = new Set<string>()
  readonly #twins = new Set<Place>()
  readonly #seats = new Map<BlockId, BlockId>()
  readonly #notePairs: (readonly [Element, Element])[] = []
  readonly #edges: Map<string, string>
  readonly #noteSeats = new WeakMap<Making, NotesSeat>()
  readonly #looks = new WeakMap<Element, SeenLook>()
  constructor(mine: DocReader, edges: ReadonlyMap<string, string>) { this.#mine = mine; this.#edges = new Map(edges) }
  get asks(): readonly Asked[] { return [...this.#asks.values()] }
  get notes(): readonly string[] { return [...this.#notes] }
  get twins(): readonly Place[] { return [...this.#twins] }
  get notePairs(): readonly (readonly [Element, Element])[] { return this.#notePairs }
  readonly say = (note: string): void => { this.#notes.add(note) }
  readonly ask = ({ place, why }: Ask): void => { this.#asks.set(`${place} ${why}`, { place, shownAt: shownAt(this.#mine, place) ?? place, why }) }
  readonly twin = (id: BlockId): void => { this.#twins.add(this.#mine.placeOf(id)) }
  readonly met = (gave: Element, came: Element): void => { this.#notePairs.push([gave, came]) }
  readonly seat = (theirs: BlockId, own: BlockId | undefined): void => { if (own === undefined) this.#seats.delete(theirs); else this.#seats.set(theirs, own) }
  readonly seatOf = (theirs: BlockId): BlockId | undefined => this.#seats.get(theirs)
  readonly notesOf = (making: Making): NotesSeat => { const seat = this.#noteSeats.get(making) ?? notesSeat(making); this.#noteSeats.set(making, seat); return seat }
  readonly edgeMade = (theirs: string, own: string): void => { this.#edges.set(theirs, own) }
  readonly edgeOf = (theirs: string): string | undefined => this.#edges.get(theirs)
  readonly look = (run: Element | undefined, paragraph: Element, inside: StyleLayers, read: () => RunFormat): RunFormat => {
    const known = run === undefined ? undefined : this.#looks.get(run)
    if (known?.paragraph === paragraph && known.inside === inside) return known.look
    const look = read()
    if (run !== undefined) this.#looks.set(run, { paragraph, inside, look })
    return look
  }
}
