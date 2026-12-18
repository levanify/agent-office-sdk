import { caretAt, placeAt, selectionFrames, type Frame } from '@office/draw'
import type { BlockId } from '../model/ids.ts'
import { textLayout, textsIn, type SeatedText } from './draw-strips.ts'
import { docOffset, drawnOffset } from './shown-paragraph.ts'
import type { PlacedStrip } from './strips.ts'

export interface BlockPlace { readonly block: BlockId; readonly offset: number }
export interface BlockCaret { readonly page: number; readonly x: number; readonly top: number; readonly height: number }
export interface PageFrame { readonly page: number; readonly frame: Frame }
interface OnPage extends SeatedText { readonly page: number }
type Read = () => readonly (readonly PlacedStrip[])[]

export class TextPlaces {
  readonly #body: Read
  readonly #around: Read
  #lines: readonly (readonly OnPage[])[] | undefined
  #blocks: ReadonlyMap<BlockId, readonly OnPage[]> | undefined
  constructor(body: Read, around: Read) { this.#body = body; this.#around = around }
  #all(): readonly (readonly OnPage[])[] {
    const around = this.#lines === undefined ? this.#around() : []
    return this.#lines ??= this.#body().map((placed, page) => [...textsIn([...placed, ...(around[page] ?? [])])].map((s) => ({ ...s, page })))
  }
  #of(block: BlockId): readonly OnPage[] {
    if (this.#blocks === undefined) {
      const out = new Map<BlockId, OnPage[]>()
      for (const line of this.#all().flat()) if (line.strip.block !== undefined) { const known = out.get(line.strip.block); if (known === undefined) out.set(line.strip.block, [line]); else known.push(line) }
      this.#blocks = out
    }
    return this.#blocks.get(block) ?? []
  }
  readonly pageOf = (block: BlockId): number | undefined => this.#of(block)[0]?.page
  readonly caretAt = ({ block, offset }: BlockPlace): BlockCaret | undefined => {
    const lines = this.#of(block), { page } = lines[0] ?? { page: 0 }
    const at = lines[0] === undefined ? 0 : drawnOffset(lines[0].strip.text.segments, offset), own = lines.findLast((l) => (l.strip.laid.lines[l.strip.line]?.from ?? 0) <= at) ?? lines[0]
    const caret = own === undefined ? undefined : caretAt(textLayout(own.strip, own.x, own.y), { paragraph: 0, at })
    return caret === undefined ? undefined : { page: own?.page ?? page, x: caret.x, top: caret.top, height: caret.height }
  }
  readonly placeAt = (page: number, x: number, y: number): BlockPlace | undefined => {
    let best: OnPage | undefined, least = Number.POSITIVE_INFINITY
    for (const line of this.#all()[page] ?? []) {
      if (line.strip.block === undefined) continue
      const { cell, strip } = line, within = strip.dress?.to ?? strip.laid.lines[strip.line]?.width ?? 0, left = cell?.x ?? line.x, right = cell === undefined ? line.x + Math.max(within, 1) : cell.x + cell.width
      const down = y < line.y ? line.y - y : y > line.y + strip.height ? y - line.y - strip.height : 0, across = x < left ? left - x : x > right ? x - right : 0, inside = cell !== undefined && y >= cell.y && y <= cell.y + cell.height && across === 0, far = inside ? down * 0.001 : down * 10 + across
      if (far < least) { least = far; best = line }
    }
    if (best?.strip.block === undefined) return undefined
    const found = placeAt(textLayout(best.strip, best.x, best.y), x, y)
    return { block: best.strip.block, offset: docOffset(best.strip.text.segments, found.at) }
  }
  readonly framesOf = (from: BlockPlace, to: BlockPlace): readonly PageFrame[] => {
    const all = this.#all().flat(), start = all.findIndex((l) => l.strip.block === from.block), end = all.findLastIndex((l) => l.strip.block === to.block), out: PageFrame[] = []
    for (const line of all.slice(Math.max(0, start), end + 1)) {
      const { strip } = line, { segments } = strip.text, range = strip.laid.lines[strip.line]
      if (range === undefined) continue
      const first = strip.block === from.block ? drawnOffset(segments, from.offset) : 0, last = strip.block === to.block ? drawnOffset(segments, to.offset) : strip.laid.shaped.text.length
      if (last < first) continue
      for (const frame of selectionFrames(textLayout(strip, line.x, line.y), { paragraph: 0, at: first }, { paragraph: 0, at: last })) out.push({ page: line.page, frame })
    }
    return out
  }
}
