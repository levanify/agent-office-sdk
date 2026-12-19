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
interface Home { readonly id: BlockId; readonly blocks: ReadonlyMap<BlockId, Element> }

export class RestingBlocks {
  readonly #doc: DocReader
  readonly #homes = new Map<BlockId, Home>()
  #last: BlockId | undefined
  constructor(doc: DocReader) { this.#doc = doc }
  #home(id: BlockId): Home {
    const made: Home = this.#homes.get(id) ?? { id, blocks: new Map(elementsOf(this.#doc.find(id) ?? { name: '', attributes: {}, children: [] }).flatMap((e) => { const own = idOf(e); return own === undefined ? [] : [[own, e] as const] })) }
    this.#homes.set(id, made)
    return made
  }
  #homeOf(id: BlockId): Home | undefined {
    const last = this.#last === undefined ? undefined : this.#homes.get(this.#last), known = last?.blocks.has(id) === true ? last : [...this.#homes.values()].find((h) => h.blocks.has(id))
    if (known !== undefined) { this.#last = known.id; return known }
    const story = this.#doc.storyOf(id), above = story?.pathTo(id).at(-2), home = above === undefined ? story?.id : idOf(above)
    this.#last = home
    return home === undefined ? undefined : this.#home(home)
  }
  readonly holderOf = (id: BlockId): BlockId | undefined => this.#homeOf(id)?.id
  readonly put = (inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void => {
    const home = this.#home(inside), now = [...home.blocks], added = blocks.flatMap((e) => { const own = idOf(e); return own === undefined ? [] : [[own, e] as const] }), at = after === null ? 0 : now.findIndex(([id]) => id === after) + 1
    this.#homes.set(inside, { id: inside, blocks: new Map([...now.slice(0, at), ...added, ...now.slice(at)]) })
  }
  readonly take = (ids: readonly BlockId[]): readonly Element[] => {
    const taken = ids.map((id) => ({ id, home: this.#homeOf(id) })), gone = new Set(ids), out = taken.flatMap(({ id, home }) => home?.blocks.get(id) ?? [])
    for (const home of new Set(taken.flatMap((t) => t.home ?? []))) this.#homes.set(home.id, { id: home.id, blocks: new Map([...home.blocks].filter(([id]) => !gone.has(id))) })
    return out
  }
  readonly emptied = (stays: (id: BlockId) => boolean): Refusal<'changed_since'> | undefined => {
    for (const { id, blocks } of this.#homes.values()) {
      const before = this.#doc.find(id)
      if (before === undefined || !stays(id) || !holders.has(before.name) || whole(before.name, [...blocks.values()]) || !whole(before.name, elementsOf(before))) continue
      return refuse('changed_since', before.name === 'w:tbl' ? 'The other rows of that table are gone, so this would remove the last one. Delete the table instead' : 'The rest of what stood there is gone, so this would leave nothing in it. Read it again')
    }
    return undefined
  }
}
