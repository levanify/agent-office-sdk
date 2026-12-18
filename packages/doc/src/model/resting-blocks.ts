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
export class RestingBlocks {
  readonly #doc: DocReader
  readonly #left = new Map<BlockId, readonly Element[]>()
  constructor(doc: DocReader) { this.#doc = doc }
  readonly #of = (holder: BlockId): readonly Element[] => this.#left.get(holder) ?? elementsOf(this.#doc.find(holder) ?? { name: '', attributes: {}, children: [] })
  readonly put = (inside: BlockId, after: BlockId | null, blocks: readonly Element[]): void => {
    const now = this.#of(inside), at = after === null ? now.findIndex((e) => !/Pr$|^w:tblGrid$/.test(e.name)) : now.findIndex((e) => idOf(e) === after) + 1
    this.#left.set(inside, at < 0 ? [...now, ...blocks] : [...now.slice(0, at), ...blocks, ...now.slice(at)])
  }
  readonly take = (ids: readonly BlockId[]): readonly Element[] => ids.flatMap((id) => {
    const above = this.#doc.storyOf(id)?.pathTo(id).at(-2), home = [...this.#left].find(([, left]) => left.some((e) => idOf(e) === id))?.[0] ?? (above === undefined ? undefined : idOf(above))
    if (home === undefined) return []
    const now = this.#of(home)
    this.#left.set(home, now.filter((e) => idOf(e) !== id))
    return now.filter((e) => idOf(e) === id)
  })
  readonly emptied = (stays: (id: BlockId) => boolean): Refusal<'changed_since'> | undefined => {
    for (const [id, left] of this.#left) {
      const before = this.#doc.find(id)
      if (before === undefined || !stays(id) || !holders.has(before.name) || whole(before.name, left) || !whole(before.name, elementsOf(before))) continue
      return refuse('changed_since', before.name === 'w:tbl' ? 'The other rows of that table are gone, so this would remove the last one. Delete the table instead' : 'The rest of what stood there is gone, so this would leave nothing in it. Read it again')
    }
    return undefined
  }
}
