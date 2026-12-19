import { KnownPictures } from '@office/draw'
import type { Element } from '@office/ooxml'

export type CleanFor = 'file' | 'screen'
export interface Uses { readonly styles: ReadonlySet<string>; readonly lists: ReadonlySet<string>; readonly labels: ReadonlySet<string>; readonly places: ReadonlySet<string>; readonly marks: boolean }
export interface ShownBlock { readonly looks: readonly (Element | undefined)[]; readonly nodes: readonly Element[]; readonly uses: Uses }
export class ShownMemory {
  readonly pictures = new KnownPictures()
  readonly #blocks = { file: new WeakMap<Element, ShownBlock>(), screen: new WeakMap<Element, ShownBlock>() }
  has(use: CleanFor, block: Element): boolean { return this.#blocks[use].has(block) }
  block(use: CleanFor, block: Element, looks: ShownBlock['looks'], make: () => ShownBlock): ShownBlock {
    const known = this.#blocks[use].get(block)
    if (known !== undefined && known.looks.every((e, i) => e === looks[i])) return known
    const made = make()
    this.#blocks[use].set(block, made)
    return made
  }
}
