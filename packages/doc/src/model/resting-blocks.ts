import { refuse, type Refusal } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { idOf } from './tree.ts'

const holders: ReadonlySet<string> = new Set(['w:tbl', 'w:tr', 'w:tc', 'w:footnote', 'w:endnote'])
const whole = (holder: string, left: readonly Element[]): boolean => {
  const blocks = left.filter((e) => !/Pr$|PrEx$|^w:tblGrid$|^w:bookmark/.test(e.name))
  return blocks.length > 0 && (holder !== 'w:tc' || blocks.at(-1)?.name !== 'w:tbl')
}
interface Home { readonly id: BlockId; readonly blocks: Map<BlockId, Element> }

export class RestingBlocks {
  readonly #doc: DocReader
  readonly #homes = new Map<BlockId, Home>()
  #last: Home | undefined
  constructor(doc: DocReader) { this.#doc = doc }
  #home(id: BlockId): Home {
    const known = this.#homes.get(id), made = known ?? { id, blocks: new Map(elementsOf(this.#doc.find(id) ?? { name: '', attributes: {}, children: [] }).flatMap((e) => { const own = idOf(e); return own === undefined ? [] : [[own, e] as const] })) }
    this.#homes.set(id, made)
    return made
  }
  #homeOf(id: BlockId): Home | undefined {
    if (this.#last?.blocks.has(id) === true) return this.#last
    const moved = [...this.#homes.values()].find((h) => h.blocks.has(id))
    if (moved !== undefined) return this.#last = moved
    const story = this.#doc.storyOf(id), above = story?.pathTo(id).at(-2), home = above === undefined ? story?.id : idOf(above)
    return this.#last = home === undefined ? undefined : this.#home(home)
  }
  readonly put = (inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void => {
    const home = this.#home(inside), now = [...home.blocks], added = blocks.flatMap((e) => { const own = idOf(e); return own === undefined ? [] : [[own, e] as const] }), at = after === null ? 0 : now.findIndex(([id]) => id === after) + 1
    home.blocks.clear()
    for (const [id, e] of [...now.slice(0, at), ...added, ...now.slice(at)]) home.blocks.set(id, e)
  }
  readonly take = (ids: readonly BlockId[]): readonly Element[] => ids.flatMap((id) => {
    const home = this.#homeOf(id), e = home?.blocks.get(id)
    home?.blocks.delete(id)
    return e ?? []
  })
  readonly emptied = (stays: (id: BlockId) => boolean): Refusal<'changed_since'> | undefined => {
    for (const { id, blocks } of this.#homes.values()) {
      const before = this.#doc.find(id)
      if (before === undefined || !stays(id) || !holders.has(before.name) || whole(before.name, [...blocks.values()]) || !whole(before.name, elementsOf(before))) continue
      return refuse('changed_since', before.name === 'w:tbl' ? 'The other rows of that table are gone, so this would remove the last one. Delete the table instead' : 'The rest of what stood there is gone, so this would leave nothing in it. Read it again')
    }
    return undefined
  }
}
