import type { Scalar } from '../model/cell.ts'
import { LineIndex } from '../values/line-index.ts'
import type { Block } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'

export interface PlacesAlong {
  readonly length: number
  readonly nodeAt: (place: number) => CellNode | undefined
  readonly plainAt: (place: number) => Scalar
  readonly isReady: (place: number) => boolean
  readonly placeOf: (node: CellNode) => number
}
export interface Stretch {
  readonly from: number
  readonly to: number
}
interface KeptBlock extends Stretch {
  readonly length: number
  readonly block: Block
}
const fewestCells = 64,
  worthwhile = 2_048,
  sparsest = 8,
  keptFor = 8,
  manyChanges = 64,
  mostBlocks = 4
const isShort = ({ from, to }: Stretch): boolean => to - from + 1 < fewestCells

export class SheetLine {
  readonly #cells: () => PlacesAlong
  readonly #changed = new Set<CellNode>()
  #index: LineIndex | undefined
  #unready = 0
  #notWorthIt: (Stretch & { readonly length: number }) | undefined
  #blocks: readonly KeptBlock[] = []
  #blockAsked: Stretch | undefined
  #asked = 0
  #lastAsked = 0
  constructor(cells: () => PlacesAlong) {
    this.#cells = cells
  }
  get indexed(): boolean {
    return this.#index !== undefined
  }
  note(node: CellNode): void {
    if (this.#index !== undefined) this.#changed.add(node)
    if (this.#blocks.length > 0) this.#blocks = []
    this.#notWorthIt = undefined
  }
  forget(now: number): void {
    if ((this.#index === undefined && this.#blocks.length === 0) || now - this.#lastAsked <= keptFor) return
    this.#index = undefined
    this.#blocks = []
    this.#asked = 0
    this.#changed.clear()
  }
  block(wanted: Stretch, now: number, read: () => Block): Block {
    const { from, to } = wanted,
      cells = this.#cells(),
      { length } = cells,
      known = this.#blocks.find((b) => b.length === length && b.from === from && b.to === to)
    if (known !== undefined) {
      this.#lastAsked = now
      return known.block
    }
    const block = read(),
      again = this.#blockAsked?.from === from && this.#blockAsked.to === to
    this.#blockAsked = wanted
    if (!again || isShort(wanted) || length < fewestCells || !areSettled(cells, wanted)) return block
    this.#lastAsked = now
    this.#blocks = [...this.#blocks.slice(1 - mostBlocks), { from, to, length, block }]
    return block
  }
  ask(wanted: Stretch, now: number, date1904: boolean): LineIndex | undefined {
    const { from, to } = wanted,
      cells = this.#cells(),
      { length, placeOf } = cells
    if (length < fewestCells || isShort(wanted)) return undefined
    const known = this.#notWorthIt
    if (known !== undefined && known.from === from && known.to === to && known.length === length) return undefined
    this.#lastAsked = now
    if (++this.#asked < 2 || this.#asked * length < worthwhile) return undefined
    for (const node of this.#changed)
      if (!node.settled && placeOf(node) >= from && placeOf(node) <= to) return undefined
    if (this.#index === undefined || (this.#changed.size > 0 && !this.#catchUp(this.#index, placeOf)))
      this.#index = this.#made(wanted, cells, date1904)
    return this.#index
  }
  #catchUp(index: LineIndex, placeOf: PlacesAlong['placeOf']): boolean {
    const ready: CellNode[] = []
    for (const node of this.#changed) if (node.settled) ready.push(node)
    if (ready.length > manyChanges + index.filled / manyChanges || index.worn) return false
    for (const node of ready) {
      const place = placeOf(node)
      if (!Object.is(index.at(place), node.value)) index.put(place, node.value)
      this.#changed.delete(node)
    }
    return true
  }
  #made(wanted: Stretch, cells: PlacesAlong, date1904: boolean): LineIndex | undefined {
    const { length, nodeAt, plainAt, isReady } = cells,
      unsettled: CellNode[] = []
    if (this.#unready > 0 && !isReady(this.#unready)) return undefined
    let filled = 0,
      last = 0
    this.#changed.clear()
    if (!areSettled(cells, wanted)) return undefined
    for (let place = 1; place <= length; place++) {
      if (!isReady(place)) {
        this.#unready = place
        return undefined
      }
      const node = nodeAt(place)
      if (node === undefined && plainAt(place) === null) continue
      if (node?.settled === false) unsettled.push(node)
      filled++
      last = place
    }
    if (last > filled * sparsest + fewestCells) {
      this.#notWorthIt = { ...wanted, length }
      return undefined
    }
    for (const node of unsettled) this.#changed.add(node)
    return new LineIndex(
      last,
      (place) => {
        const node = nodeAt(place)
        return node === undefined ? plainAt(place) : node.settled ? node.value : null
      },
      date1904,
    )
  }
}
function areSettled({ length, nodeAt, isReady }: PlacesAlong, { from, to }: Stretch): boolean {
  for (let place = from, last = Math.min(to, length); place <= last; place++)
    if (nodeAt(place)?.settled === false || !isReady(place)) return false
  return true
}
