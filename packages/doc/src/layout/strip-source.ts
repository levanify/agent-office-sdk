import type { Element } from '@office/ooxml'
import type { LayoutWork } from './layout-work.ts'
import { asTyped, blockStrips, freshStart } from './stack.ts'
import type { Carry, RowStrip, Strip } from './strips.ts'
import { splitRow } from './table-strips.ts'

export class StripSource {
  readonly #blocks: readonly Element[]
  readonly #width: number
  readonly #work: LayoutWork
  readonly #ends: () => readonly Strip[]
  readonly #made: Strip[] = []
  readonly #starts: Map<number, { readonly at: number; readonly carry: Carry }> | undefined
  #offset = 0
  #at = 0
  #carry = freshStart
  constructor(blocks: readonly Element[], width: number, work: LayoutWork, ends: () => readonly Strip[], varying = false) { this.#starts = varying ? new Map() : undefined; this.#blocks = blocks; this.#width = width; this.#work = work; this.#ends = ends }
  get(index: number): Strip | undefined {
    const local = index - this.#offset
    while (this.#made.length <= local && this.#at <= this.#blocks.length) this.#more()
    return this.#made[local]
  }
  atWidth(width: number, index: number, split: boolean): StripSource {
    if (width === this.#width || this.#starts === undefined) return this
    const next = new StripSource(this.#blocks, width, this.#work, this.#ends, true)
    next.#offset = index
    let boundary = index
    while (boundary < this.#offset + this.#made.length && ((split && boundary === index) || !this.#starts.has(boundary))) {
      const strip = this.#made[boundary - this.#offset]
      if (strip !== undefined) next.#made.push(strip)
      boundary++
    }
    const start = this.#starts.get(boundary)
    next.#at = start?.at ?? this.#at
    next.#carry = start?.carry ?? this.#carry
    return next
  }
  split(strip: RowStrip, room: number): readonly [RowStrip, RowStrip] | undefined {
    const { splits } = this.#work.memory, known = splits.get(strip)
    if (known?.room === room) return known.halves
    const halves = splitRow(strip, room)
    splits.set(strip, { room, halves })
    return halves
  }
  #block(at: number): Element | undefined { const e = this.#blocks[at]; return e === undefined ? undefined : asTyped(e, this.#work) }
  #more(): void {
    this.#starts?.set(this.#offset + this.#made.length, { at: this.#at, carry: this.#carry })
    const at = this.#at++, e = this.#block(at)
    if (e === undefined) { this.#made.push(...this.#ends()); return }
    const { strips, carry } = blockStrips(e, { previous: this.#block(at - 1), next: this.#block(at + 1), carry: this.#carry, width: this.#width }, this.#work)
    for (const s of strips) this.#made.push(s)
    this.#carry = carry
  }
}
