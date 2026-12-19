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
const byId = (blocks: readonly Element[]): readonly (readonly [BlockId, Element])[] => blocks.flatMap((e) => { const own = idOf(e); return own === undefined ? [] : [[own, e] as const] })

export class RestingBlocks {
  readonly #doc: DocReader
  readonly #holding = new Map<BlockId, Map<BlockId, Element>>()
  readonly #placed = new Map<BlockId, { readonly holder: BlockId; readonly element: Element } | 'taken'>()
  constructor(doc: DocReader) { this.#doc = doc }
  #blocksIn(id: BlockId): Map<BlockId, Element> | undefined {
    const known = this.#holding.get(id), before = known === undefined ? this.#doc.find(id) : undefined
    if (before === undefined || !holders.has(before.name)) return known
    const blocks = new Map(byId(elementsOf(before)))
    this.#holding.set(id, blocks)
    return blocks
  }
  readonly holderOf = (id: BlockId): BlockId | undefined => {
    const placed = this.#placed.get(id)
    if (placed !== undefined) return placed === 'taken' ? undefined : placed.holder
    const story = this.#doc.storyOf(id), above = story?.pathTo(id).at(-2)
    return above === undefined ? story?.id : idOf(above)
  }
  readonly put = (inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void => {
    const added = byId(blocks), there = this.#blocksIn(inside)
    for (const [id, element] of added) this.#placed.set(id, { holder: inside, element })
    if (there === undefined) return
    const now = [...there], at = after === null ? 0 : now.findIndex(([id]) => id === after) + 1
    this.#holding.set(inside, new Map([...now.slice(0, at), ...added, ...now.slice(at)]))
  }
  readonly take = (ids: readonly BlockId[]): readonly Element[] => ids.flatMap((id) => {
    const placed = this.#placed.get(id), holder = this.holderOf(id), element = placed === undefined ? this.#doc.find(id) : placed === 'taken' ? undefined : placed.element
    if (holder !== undefined) this.#blocksIn(holder)?.delete(id)
    this.#placed.set(id, 'taken')
    return element ?? []
  })
  readonly emptied = (stays: (id: BlockId) => boolean): Refusal<'changed_since'> | undefined => {
    for (const [id, blocks] of this.#holding) {
      const before = this.#doc.find(id)
      if (before === undefined || !stays(id) || whole(before.name, [...blocks.values()]) || !whole(before.name, elementsOf(before))) continue
      return refuse('changed_since', before.name === 'w:tbl' ? 'The other rows of that table are gone, so this would remove the last one. Delete the table instead' : 'The rest of what stood there is gone, so this would leave nothing in it. Read it again')
    }
    return undefined
  }
}
