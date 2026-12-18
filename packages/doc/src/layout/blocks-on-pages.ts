import type { BlockId } from '../model/ids.ts'
import { textsIn } from './draw-strips.ts'
import type { LayoutMemory, Whereabouts } from './layout-work.ts'
import type { LaidPage } from './paginate.ts'

export class BlocksOnPages {
  readonly #pages: readonly LaidPage[]
  readonly #memory: Pick<LayoutMemory, 'blocksIn'>
  readonly #first = new Map<BlockId, number | undefined>()
  #sections: ReadonlyMap<number, number> | undefined
  constructor(pages: readonly LaidPage[], memory: Pick<LayoutMemory, 'blocksIn'>) { this.#pages = pages; this.#memory = memory }
  has(page: number, block: BlockId): boolean {
    const { blocksIn } = this.#memory
    return this.#pages[page]?.regions.some((r) => r.columns.some(({ filled }) => {
      const known = blocksIn.get(filled), ids = known ?? new Set([...textsIn([...filled.placed, ...(filled.feet?.placed ?? [])])].flatMap(({ strip }) => (strip.block === undefined ? [] : [strip.block])))
      if (known === undefined) blocksIn.set(filled, ids)
      return ids.has(block)
    })) === true
  }
  first(block: BlockId): number | undefined {
    if (this.#first.has(block)) return this.#first.get(block)
    const at = this.#pages.findIndex((_, i) => this.has(i, block)), found = at < 0 ? undefined : at
    this.#first.set(block, found)
    return found
  }
  pagesIn(section: number): number {
    if (this.#sections === undefined) {
      const counts = new Map<number, number>()
      for (const p of this.#pages) counts.set(p.section.number, (counts.get(p.section.number) ?? 0) + 1)
      this.#sections = counts
    }
    return this.#sections.get(section) ?? 1
  }
  where(block: BlockId): Whereabouts | undefined {
    const at = this.first(block), page = at === undefined ? undefined : this.#pages[at]
    return page === undefined ? undefined : { page: page.label, section: String(page.section.number), sectionPages: String(this.pagesIn(page.section.number)) }
  }
}
