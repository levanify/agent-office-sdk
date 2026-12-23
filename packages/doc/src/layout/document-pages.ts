import { ParagraphCache, type FontBook, type PageDrawing, type Pages } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { BlockId } from '../model/ids.ts'
import { Kept, type LayoutMemory, type PageParts, type Whereabouts } from './layout-work.ts'
import { LayoutRun, unknownYet } from './layout-run.ts'
import { drawParts, notExactIn, paintedBorder, sameParts } from './page-parts.ts'
import type { LaidPage } from './paginate.ts'
import {
  TextPlaces,
  type BlockCaret,
  type BlockPlace,
  type PageFrame,
  type PageLine,
  type PageRange,
  type UpChoice,
} from './text-places.ts'
import { cellsOfPage, drawingsIn, textsOfPage, type PageCell, type PageDrawn, type PageText } from './things-on-page.ts'
import { typedIn, type Typing } from './typing.ts'

export interface PageSize {
  readonly width: number
  readonly height: number
}
export interface PageSeat {
  readonly run: LayoutRun
  readonly page: LaidPage
}
export interface DocumentPages extends Pages {
  readonly sizeOf: (index: number) => PageSize | undefined
  readonly pageOf: (block: BlockId) => number | undefined
  readonly countersAt: (block: BlockId) => Whereabouts | undefined
  readonly numberOf: (block: BlockId) => string | undefined
  readonly placeAt: (page: number, x: number, y: number) => BlockPlace | undefined
  readonly caretAt: (place: BlockPlace, page?: number) => BlockCaret | undefined
  readonly lineOf: (place: BlockPlace, page?: number) => PageLine | undefined
  readonly upright: (from: BlockPlace, x: number, by: 1 | -1, choice?: UpChoice) => BlockPlace | undefined
  readonly linesOn: (page: number) => readonly PageLine[]
  readonly framesOf: (from: BlockPlace, to: BlockPlace, on?: PageRange) => readonly PageFrame[]
  readonly drawingsOn: (index: number) => readonly PageDrawn[]
  readonly cellsOn: (index: number) => readonly PageCell[]
  readonly textsOn: (index: number) => readonly PageText[]
  readonly memory: LayoutMemory
  readonly parts: (index: number) => PageParts | undefined
  readonly seats: readonly PageSeat[]
}
export interface PagesInSteps extends DocumentPages {
  readonly done: boolean
  readonly isCurrent: (index: number) => boolean
  readonly go: (enough?: () => boolean) => boolean
}
const newMemory = (fonts: FontBook): LayoutMemory => ({
  cache: new ParagraphCache(fonts),
  paragraphs: new WeakMap(),
  drawn: new Kept(),
  blocks: new WeakMap(),
  fills: new WeakMap(),
  edges: new WeakMap(),
  blocksIn: new WeakMap(),
  rules: new WeakMap(),
  tables: new WeakMap(),
  splits: new WeakMap(),
})
const mostPasses = 4

class Steps implements PagesInSteps {
  readonly memory: LayoutMemory
  readonly media: Pages['media']
  readonly #run: LayoutRun
  readonly #version: number
  readonly #parts = new Map<number, { readonly seat: PageSeat; readonly parts: PageParts }>()
  readonly #drawn = new Map<number, { readonly seat: PageSeat; readonly drawing: PageDrawing }>()
  #made: PageSeat[] = []
  #earlier: readonly PageSeat[]
  #seats: readonly PageSeat[] | undefined
  #work: Generator<LaidPage, undefined> | undefined
  #passes = 1
  #places: TextPlaces | undefined
  constructor(
    doc: DocReader,
    fonts: FontBook,
    before: DocumentPages | undefined,
    typing: Typing | undefined,
    hidden?: ReadonlySet<Element>,
    flowWidth?: number,
  ) {
    const previous = before?.seats[0]?.run.doc === doc && before.memory.cache.fonts === fonts ? before : undefined
    this.memory = previous?.memory ?? newMemory(fonts)
    this.media = doc.media
    this.#version = doc.version
    this.#earlier = previous?.seats ?? []
    this.#run = new LayoutRun(
      doc,
      this.memory,
      typing === undefined ? undefined : typedIn(doc, typing),
      hidden,
      flowWidth,
    )
    this.#work = this.#run.pages()
  }
  get done(): boolean {
    return this.#work === undefined
  }
  get seats(): readonly PageSeat[] {
    return (this.#seats ??= [...this.#made, ...this.#earlier.slice(this.#made.length)])
  }
  get count(): number {
    return Math.max(this.#made.length, this.#earlier.length)
  }
  readonly go = (enough?: () => boolean): boolean => {
    while (this.#work !== undefined && this.#run.doc.version === this.#version) {
      const next = this.#work.next()
      if (next.done === true) this.#finishPass()
      else this.#made.push({ run: this.#run, page: next.value })
      this.#seats = undefined
      this.#places = undefined
      if (enough?.() === true) break
    }
    return this.done
  }
  #finishPass(): void {
    const again = this.#run.learn(this.#made.map((s) => s.page)) && this.#passes < mostPasses
    this.#earlier = again ? this.#made : []
    if (again) {
      this.#made = []
      this.#passes++
    }
    this.#work = again ? this.#run.pages() : undefined
    this.#parts.clear()
    this.#drawn.clear()
  }
  readonly isCurrent = (index: number): boolean => {
    const seat = this.#made[index]
    return (
      seat !== undefined && (this.done || (this.#passes === 1 && !this.#run.asks && !this.#run.showsTotals(seat.page)))
    )
  }
  #seat(index: number): PageSeat | undefined {
    return this.#made[index] ?? this.#earlier[index]
  }
  readonly parts = (index: number): PageParts | undefined => {
    const seat = this.#seat(index),
      known = this.#parts.get(index)
    if (seat === undefined || known?.seat === seat) return known?.parts
    const parts = seat.run.parts(
      seat.page,
      this.done ? undefined : this.#earlier.length > 0 ? String(this.#earlier.length) : unknownYet,
    )
    this.#parts.set(index, { seat, parts })
    return parts
  }
  readonly page = (index: number): PageDrawing | undefined => {
    const seat = this.#seat(index),
      made = this.parts(index),
      known = this.#drawn.get(index)
    if (seat === undefined || made === undefined || known?.seat === seat) return known?.drawing
    const { shape, label, limits } = seat.page,
      border = paintedBorder(seat.run.doc, seat.page),
      borderKey = border === undefined ? undefined : JSON.stringify(border),
      old = this.memory.drawn.get(index),
      kept = old !== undefined && old.border === borderKey && sameParts(old.parts, made) ? old.drawing : undefined,
      title = seat.page.continuous === true ? 'Continuous' : `Page ${label}`
    const drawing: PageDrawing =
      kept?.width === shape.width && kept.height === shape.height && kept.title === title
        ? kept
        : {
            title,
            width: shape.width,
            height: shape.height,
            instructions: drawParts(border, seat.page, made),
            notExact: [...notExactIn(made), ...limits],
          }
    this.#drawn.set(index, { seat, drawing })
    this.memory.drawn.keep(index, { parts: made, drawing, border: borderKey })
    return drawing
  }
  readonly sizeOf = (index: number): PageSize | undefined => {
    const shape = this.#seat(index)?.page.shape
    return shape === undefined ? undefined : { width: shape.width, height: shape.height }
  }
  get #text(): TextPlaces {
    return (this.#places ??= new TextPlaces(
      this.seats.map((s) => s.page),
      this.memory,
      this.parts,
    ))
  }
  readonly pageOf = (block: BlockId): number | undefined => this.#text.pageOf(block)
  readonly countersAt = (block: BlockId): Whereabouts | undefined => this.#text.countersAt(block)
  readonly numberOf = (block: BlockId): string | undefined => {
    const at = this.pageOf(block)
    return at === undefined || this.#seat(at)?.page.continuous === true ? undefined : this.#seat(at)?.page.label
  }
  readonly placeAt = (page: number, x: number, y: number): BlockPlace | undefined => this.#text.placeAt(page, x, y)
  readonly caretAt = (place: BlockPlace, page?: number): BlockCaret | undefined => this.#text.caretAt(place, page)
  readonly lineOf = (place: BlockPlace, page?: number): PageLine | undefined => this.#text.lineOf(place, page)
  readonly upright = (from: BlockPlace, x: number, by: 1 | -1, choice: UpChoice = {}): BlockPlace | undefined =>
    this.#text.upright(from, x, by, choice)
  readonly linesOn = (page: number): readonly PageLine[] => this.#text.linesOn(page)
  readonly framesOf = (from: BlockPlace, to: BlockPlace, on?: PageRange): readonly PageFrame[] =>
    this.#text.framesOf(from, to, on)
  readonly drawingsOn = (index: number): readonly PageDrawn[] => {
    const seat = this.#seat(index),
      parts = this.parts(index)
    return seat === undefined || parts === undefined ? [] : drawingsIn(seat.page, parts)
  }
  readonly textsOn = (index: number): readonly PageText[] => {
    const seat = this.#seat(index),
      parts = this.parts(index)
    return seat === undefined || parts === undefined ? [] : textsOfPage(seat.page, parts)
  }
  readonly cellsOn = (index: number): readonly PageCell[] => {
    const parts = this.parts(index)
    return parts === undefined ? [] : cellsOfPage(parts)
  }
}
export const flowInSteps = (
  doc: DocReader,
  fonts: FontBook,
  width: number,
  before?: DocumentPages,
  typing?: Typing,
  hidden?: ReadonlySet<Element>,
): PagesInSteps => new Steps(doc, fonts, before, typing, hidden, width)
export const layOutInSteps = (
  doc: DocReader,
  fonts: FontBook,
  before?: DocumentPages,
  typing?: Typing,
  hidden?: ReadonlySet<Element>,
): PagesInSteps => new Steps(doc, fonts, before, typing, hidden)
export function documentPages(doc: DocReader, fonts: FontBook, before?: DocumentPages, typing?: Typing): DocumentPages {
  const pages = layOutInSteps(doc, fonts, before, typing)
  pages.go()
  return pages
}
