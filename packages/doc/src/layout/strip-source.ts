import type { Element } from '@office/ooxml'
import type { LayoutWork } from './layout-work.ts'
import { asTyped, blockStrips, freshStart } from './stack.ts'
import type { Strip } from './strips.ts'

export class StripSource {
  readonly #blocks: readonly Element[]
  readonly #width: number
  readonly #work: LayoutWork
  readonly #ends: () => readonly Strip[]
  readonly #made: Strip[] = []
  #at = 0
  #carry = freshStart
  constructor(blocks: readonly Element[], width: number, work: LayoutWork, ends: () => readonly Strip[]) { this.#blocks = blocks; this.#width = width; this.#work = work; this.#ends = ends }
  get(index: number): Strip | undefined {
    while (this.#made.length <= index && this.#at <= this.#blocks.length) this.#more()
    return this.#made[index]
  }
  #block(at: number): Element | undefined { const e = this.#blocks[at]; return e === undefined ? undefined : asTyped(e, this.#work) }
  #more(): void {
    const at = this.#at++, e = this.#block(at)
    if (e === undefined) { this.#made.push(...this.#ends()); return }
    const { strips, carry } = blockStrips(e, { previous: this.#block(at - 1), next: this.#block(at + 1), carry: this.#carry, width: this.#width }, this.#work)
    for (const s of strips) this.#made.push(s)
    this.#carry = carry
  }
}
