import { caretAt, placeAt, selectionFrames, type Frame } from '@office/draw'
import type { BlockId } from '../model/ids.ts'
import { BlocksOnPages } from './blocks-on-pages.ts'
import { textLayout, textsIn, type SeatedText } from './draw-strips.ts'
import type { LayoutMemory, PageParts, Whereabouts } from './layout-work.ts'
import type { LaidPage } from './paginate.ts'
import { docOffset, drawnOffset } from './shown-paragraph.ts'
import type { PlacedStrip } from './strips.ts'
import { cellsAround, firstLine, isIn } from './up-and-down.ts'

export interface BlockPlace { readonly block: BlockId; readonly offset: number; readonly endOfLine?: true }
export interface BlockCaret { readonly page: number; readonly x: number; readonly top: number; readonly height: number }
export interface PageFrame { readonly page: number; readonly frame: Frame }
export interface PageRange { readonly from: number; readonly to: number }
export interface UpChoice { readonly page?: number | undefined; readonly screen?: number | undefined }
export type PagePart = 'body' | 'notes' | 'header' | 'footer'
export interface PageLine { readonly page: number; readonly part: PagePart; readonly block: BlockId; readonly from: number; readonly to: number; readonly x: number; readonly top: number; readonly width: number; readonly height: number }
interface OnPage extends SeatedText { readonly page: number; readonly part: PagePart; readonly flow: number; readonly block: BlockId; readonly repeated: boolean }
interface Found { readonly line: OnPage; readonly at: number }

const partsInOrder = ['body', 'notes', 'header', 'footer'] as const
const holds = ({ strip }: OnPage, at: number, endOfLine: boolean): boolean => { const line = strip.laid.lines[strip.line]; return line !== undefined && (strip.line === 0 || (endOfLine ? line.from < at : line.from <= at)) }
export class TextPlaces {
  readonly #pages: readonly LaidPage[]
  readonly #parts: (page: number) => PageParts | undefined
  readonly #blocks: BlocksOnPages
  readonly #lines = new Map<number, readonly OnPage[]>()
  constructor(pages: readonly LaidPage[], memory: Pick<LayoutMemory, 'blocksIn'>, parts: (page: number) => PageParts | undefined) { this.#pages = pages; this.#parts = parts; this.#blocks = new BlocksOnPages(pages, memory) }
  #on(page: number): readonly OnPage[] {
    const known = this.#lines.get(page), parts = known === undefined ? this.#parts(page) : undefined
    if (known !== undefined || parts === undefined) return known ?? []
    const made = partsInOrder.flatMap((part) => parts[part].flatMap((p: PlacedStrip & { readonly flow?: number }) => [...textsIn([p])].flatMap((s): readonly OnPage[] => (s.strip.block === undefined ? [] : [{ ...s, page, part, flow: p.flow ?? 0, block: s.strip.block, repeated: p.repeated === true }]))))
    this.#lines.set(page, made)
    return made
  }
  #pagesOf(block: BlockId, hint: number | undefined): readonly number[] {
    const first = this.#blocks.first(block), out: number[] = []
    if (first !== undefined) { for (let at = first; this.#blocks.has(at, block); at++) out.push(at); return out }
    if (hint !== undefined && this.#on(hint).some((l) => l.block === block)) return [hint]
    const found = this.#pages.findIndex((_, page) => this.#on(page).some((l) => l.block === block))
    return found < 0 ? [] : [found]
  }
  #line({ block, offset, endOfLine }: BlockPlace, hint: number | undefined): Found | undefined {
    const lines = this.#pagesOf(block, hint).flatMap((page) => this.#on(page).filter((l) => l.block === block)), [top] = lines
    if (top === undefined) return undefined
    const at = drawnOffset(top.strip.text.segments, offset), number = lines.reduce((most, l) => (l.strip.line > most && holds(l, at, endOfLine === true) ? l.strip.line : most), 0), all = lines.filter((l) => l.strip.line === number), line = all.find((l) => l.page === hint) ?? all[0] ?? top
    return { line, at }
  }
  #said({ strip, page, part, block, x, y }: OnPage): PageLine {
    const range = strip.laid.lines[strip.line], { segments } = strip.text
    return { page, part, block, from: docOffset(segments, range?.from ?? 0), to: docOffset(segments, range?.to ?? 0), x: x + strip.left + (range?.x ?? 0), top: y + strip.lead, width: range?.width ?? 0, height: range?.height ?? strip.height }
  }
  #placeIn(line: OnPage, x: number, y: number): BlockPlace {
    const { strip, block } = line, { at } = placeAt(textLayout(strip, line.x, line.y), x, y), range = strip.laid.lines[strip.line], offset = docOffset(strip.text.segments, at)
    return range !== undefined && at === range.to && at > range.from && strip.line < strip.laid.lines.length - 1 ? { block, offset, endOfLine: true } : { block, offset }
  }
  readonly countersAt = (block: BlockId): Whereabouts | undefined => this.#blocks.where(block)
  readonly pageOf = (block: BlockId): number | undefined => this.#pagesOf(block, undefined)[0]
  readonly linesOn = (page: number): readonly PageLine[] => this.#on(page).filter((l) => !l.repeated).map((l) => this.#said(l))
  readonly lineOf = (place: BlockPlace, page?: number): PageLine | undefined => { const found = this.#line(place, page); return found === undefined ? undefined : this.#said(found.line) }
  readonly caretAt = (place: BlockPlace, page?: number): BlockCaret | undefined => {
    const found = this.#line(place, page), caret = found === undefined ? undefined : caretAt(textLayout(found.line.strip, found.line.x, found.line.y), { paragraph: 0, at: found.at })
    return found === undefined || caret === undefined ? undefined : { page: found.line.page, x: caret.x, top: caret.top, height: caret.height }
  }
  readonly placeAt = (page: number, x: number, y: number): BlockPlace | undefined => {
    let best: OnPage | undefined, least = Number.POSITIVE_INFINITY
    for (const line of this.#on(page)) {
      const { cell, strip } = line, within = strip.dress?.to ?? strip.laid.lines[strip.line]?.width ?? 0, left = cell?.x ?? line.x, right = cell === undefined ? line.x + Math.max(within, 1) : cell.x + cell.width
      const down = y < line.y ? line.y - y : y > line.y + strip.height ? y - line.y - strip.height : 0, across = x < left ? left - x : x > right ? x - right : 0, inside = cell !== undefined && y >= cell.y && y <= cell.y + cell.height && across === 0, far = inside ? down * 0.001 : down * 10 + across
      if (far < least) { least = far; best = line }
    }
    return best === undefined ? undefined : this.#placeIn(best, x, y)
  }
  readonly upright = (from: BlockPlace, x: number, by: 1 | -1, { page, screen }: UpChoice): BlockPlace | undefined => {
    const start = this.#line(from, page)?.line
    let now = start, best: OnPage | undefined, gone = 0
    while (now !== undefined) {
      const next = this.#next(now, x, by)
      if (next === undefined) break
      gone += this.#between(now, next, by)
      if (best !== undefined && gone > (screen ?? 0)) break
      best = now = next
      if (screen === undefined) break
    }
    return best === undefined ? undefined : this.#placeIn(best, x, best.y + best.strip.lead + 1)
  }
  #between(a: OnPage, b: OnPage, by: 1 | -1): number {
    if (a.page === b.page) return Math.max(0, (b.y - a.y) * by)
    const [upper, lower] = by > 0 ? [a, b] : [b, a]
    return (this.#pages[upper.page]?.shape.height ?? 0) - upper.y + lower.y
  }
  #next(line: OnPage, x: number, by: 1 | -1): OnPage | undefined {
    const here = this.#on(line.page).filter((l) => l.part === line.part && (!l.repeated || line.repeated) && l.flow === line.flow)
    let top = line.y, bottom = line.y + line.strip.height
    for (const cell of [...cellsAround(line.cell), undefined]) {
      const beyond = here.filter((l) => l !== line && (cell === undefined || isIn(l, cell)) && (by > 0 ? l.y >= bottom - 0.5 : l.y + l.strip.height <= top + 0.5)), found = firstLine(beyond, cell, x, by)
      if (found !== undefined) return found
      if (cell !== undefined) ({ y: top } = cell)
      if (cell !== undefined) bottom = cell.y + cell.height
    }
    const all = this.#on(line.page).filter((l) => l.part === line.part && !l.repeated && (l.flow - line.flow) * by > 0), flow = by > 0 ? all[0]?.flow : all.at(-1)?.flow
    if (flow !== undefined) return firstLine(all.filter((l) => l.flow === flow), undefined, x, by)
    if (line.part === 'header' || line.part === 'footer') return undefined
    const far = line.part === 'notes' ? 1 : this.#pages.length
    for (let page = line.page + by; page >= 0 && page < this.#pages.length && Math.abs(page - line.page) <= far; page += by) {
      const there = this.#on(page).filter((l) => l.part === line.part && !l.repeated), next = by > 0 ? there[0]?.flow : there.at(-1)?.flow
      if (next !== undefined) return firstLine(there.filter((l) => l.flow === next), undefined, x, by)
    }
    return undefined
  }
  readonly framesOf = (from: BlockPlace, to: BlockPlace, on?: PageRange): readonly PageFrame[] => {
    const start = this.#line(from, on?.from), end = this.#line(to, on?.from), out: PageFrame[] = []
    if (start === undefined || end === undefined) return out
    const { part, page: first } = start.line, last = part === 'header' || part === 'footer' ? first : end.line.page
    for (let page = Math.max(first, on?.from ?? first); page <= Math.min(last, on?.to ?? last); page++) {
      const lines = this.#on(page).filter((l) => l.part === part && !l.repeated), a = lines.findIndex((l) => l.block === from.block), b = lines.findLastIndex((l) => l.block === to.block)
      for (const line of lines.slice(Math.max(0, a), b < 0 ? undefined : b + 1)) {
        const { strip } = line, low = line.block === from.block ? start.at : 0, high = line.block === to.block ? end.at : strip.laid.shaped.text.length
        if (high >= low) for (const frame of selectionFrames(textLayout(strip, line.x, line.y), { paragraph: 0, at: low }, { paragraph: 0, at: high })) out.push({ page, frame })
      }
    }
    return out
  }
}
