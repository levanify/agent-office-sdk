import type { DocReader } from '../model/doc.ts'
import { headingsOf } from '../model/headings.ts'
import type { BlockId } from '../model/ids.ts'
import type { DocView } from './doc-view.ts'

export class OutlineFacts {
  #version = -1
  #of: DocReader | undefined
  #headings: readonly { readonly block: BlockId; readonly seat: number }[] = []
  #numbers: ReadonlyMap<string, string> = new Map()
  #read(doc: DocReader): void { if (this.#of === doc && this.#version === doc.version) return; this.#of = doc; this.#version = doc.version; this.#headings = headingsOf(doc).map(({ block }) => ({ block, seat: doc.blockAt(block) ?? 0 })) }
  readonly numbers = ({ doc, pages }: DocView): ReadonlyMap<string, string> => {
    this.#read(doc)
    const next = new Map(this.#headings.flatMap(({ block }) => { const number = pages.numberOf(block); return number === undefined ? [] : [[String(block), number] as const] })), same = next.size === this.#numbers.size && [...next].every(([block, number]) => this.#numbers.get(block) === number)
    if (!same) this.#numbers = next
    return this.#numbers
  }
  readonly headingAt = ({ doc, over, body }: DocView): string | undefined => {
    this.#read(doc)
    const at = body.at.get(over.from.block)
    return at === undefined ? undefined : this.#headings.findLast((h) => (body.at.get(h.block) ?? Infinity) <= at)?.block
  }
}
