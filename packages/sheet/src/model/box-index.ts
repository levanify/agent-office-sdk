import type { Box } from './address.ts'
import { crosses } from './boxes.ts'

class Held<Item> {
  readonly box: Box
  readonly #items = new Set<Item>()
  constructor(box: Box) { this.box = box }
  get items(): ReadonlySet<Item> { return this.#items }
  readonly add = (item: Item): void => { this.#items.add(item) }
  readonly remove = (item: Item): boolean => this.#items.delete(item)
}
const tallBits = 8, wideBits = 4, columnsOfTiles = 2_048, mostTiles = 512
const nameOf = ({ fromRow, fromColumn, toRow, toColumn }: Box): string => `${fromRow} ${fromColumn} ${toRow} ${toColumn}`
function tilesOf({ fromRow, fromColumn, toRow, toColumn }: Box): readonly number[] | undefined {
  const top = fromRow >> tallBits, left = fromColumn >> wideBits, tall = (toRow >> tallBits) - top + 1, wide = (toColumn >> wideBits) - left + 1
  return tall * wide > mostTiles ? undefined : Array.from({ length: tall * wide }, (_, i) => (top + Math.floor(i / wide)) * columnsOfTiles + left + i % wide)
}

export class BoxIndex<Item> {
  readonly #held = new Map<string, Held<Item>>()
  readonly #tiles = new Map<number, Set<Held<Item>>>()
  readonly #large = new Set<Held<Item>>()
  readonly add = (box: Box, item: Item): void => {
    const name = nameOf(box), known = this.#held.get(name)
    if (known !== undefined) { known.add(item); return }
    const held = new Held<Item>(box), tiles = tilesOf(box)
    held.add(item)
    this.#held.set(name, held)
    if (tiles === undefined) { this.#large.add(held); return }
    for (const tile of tiles) { const here = this.#tiles.get(tile); if (here === undefined) this.#tiles.set(tile, new Set([held])); else here.add(held) }
  }
  readonly remove = (box: Box, item: Item): void => {
    const name = nameOf(box), held = this.#held.get(name)
    if (held === undefined || !held.remove(item) || held.items.size > 0) return
    this.#held.delete(name)
    this.#large.delete(held)
    for (const tile of tilesOf(box) ?? []) this.#tiles.get(tile)?.delete(held)
  }
  readonly crossing = (boxes: readonly Box[]): ReadonlyMap<Box, ReadonlySet<Item>> => {
    const found = new Map<Box, ReadonlySet<Item>>(), take = (held: Iterable<Held<Item>>, box: Box): void => { for (const h of held) if (!found.has(h.box) && crosses(h.box, box)) found.set(h.box, h.items) }
    for (const box of boxes) {
      const tiles = tilesOf(box)
      if (tiles === undefined) { take(this.#held.values(), box); continue }
      for (const tile of tiles) take(this.#tiles.get(tile) ?? [], box)
      take(this.#large, box)
    }
    return found
  }
}
