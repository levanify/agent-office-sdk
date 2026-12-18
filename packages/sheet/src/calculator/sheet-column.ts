import { ColumnIndex } from '../values/column-index.ts'
import type { Block, Range } from '../values/value.ts'
import type { CellGrid } from './cell-grid.ts'
import type { CellNode } from './cell-node.ts'

interface KeptBlock { readonly range: Range; readonly height: number; readonly block: Block }
const fewestRows = 64, worthwhile = 2_048, sparsest = 8, keptFor = 8, manyChanges = 64, mostBlocks = 4
const sameRows = (a: Range | undefined, b: Range): boolean => a !== undefined && a.fromRow === b.fromRow && a.toRow === b.toRow
export class SheetColumn {
  readonly #column: number
  readonly #grid: CellGrid
  readonly #changed = new Set<CellNode>()
  #index: ColumnIndex | undefined
  #blocks: readonly KeptBlock[] = []
  #blockAsked: Range | undefined
  #asked = 0
  #lastAsked = 0
  constructor(column: number, grid: CellGrid) { this.#column = column; this.#grid = grid }
  get indexed(): boolean { return this.#index !== undefined }
  note(node: CellNode): void {
    if (this.#index !== undefined) this.#changed.add(node)
    if (this.#blocks.length > 0) this.#blocks = []
  }
  forget(now: number): void {
    if (this.#index === undefined && this.#blocks.length === 0 || now - this.#lastAsked <= keptFor) return
    this.#index = undefined
    this.#blocks = []
    this.#asked = 0
    this.#changed.clear()
  }
  block(range: Range, nodes: readonly CellNode[], now: number, read: () => Block): Block {
    const { height } = this.#grid, known = this.#blocks.find((b) => b.height === height && sameRows(b.range, range))
    if (known !== undefined) { this.#lastAsked = now; return known.block }
    const block = read(), again = sameRows(this.#blockAsked, range)
    this.#blockAsked = range
    if (!again || height < fewestRows || range.rows < fewestRows || !this.#settledIn(range, nodes)) return block
    this.#lastAsked = now
    this.#blocks = [...this.#blocks.slice(1 - mostBlocks), { range, height, block }]
    return block
  }
  #settledIn(range: Range, nodes: readonly CellNode[]): boolean {
    const rows = this.#grid.filledRows
    for (let i = this.#grid.firstFrom(range.fromRow); i < rows.length; i++) {
      const row = rows[i] ?? 0
      if (row > range.toRow) return true
      if (nodes[this.#grid.at(row, this.#column) - 1]?.settled === false) return false
    }
    return true
  }
  ask(range: Range, nodes: readonly CellNode[], now: number, date1904: boolean): ColumnIndex | undefined {
    const { height } = this.#grid
    if (height < fewestRows || range.rows < fewestRows) return undefined
    this.#lastAsked = now
    if (++this.#asked < 2 || this.#asked * height < worthwhile) return undefined
    for (const node of this.#changed) if (!node.settled && node.at.row >= range.fromRow && node.at.row <= range.toRow) return undefined
    if (this.#index === undefined || this.#changed.size > 0 && !this.#catchUp(this.#index)) this.#index = this.#made(range, nodes, date1904)
    return this.#index
  }
  #catchUp(index: ColumnIndex): boolean {
    const ready: CellNode[] = []
    for (const node of this.#changed) if (node.settled) ready.push(node)
    if (ready.length > manyChanges + index.filled / manyChanges || index.worn) return false
    for (const node of ready) {
      if (!Object.is(index.at(node.at.row), node.value)) index.put(node.at.row, node.value)
      this.#changed.delete(node)
    }
    return true
  }
  #made(range: Range, nodes: readonly CellNode[], date1904: boolean): ColumnIndex | undefined {
    const unsettled: CellNode[] = [], rows = this.#grid.filledRows, nodeAt = (row: number): CellNode | undefined => nodes[this.#grid.at(row, this.#column) - 1]
    let filled = 0, last = 0
    this.#changed.clear()
    for (const row of rows) {
      const node = nodeAt(row)
      if (node === undefined) continue
      if (!node.settled) { if (row >= range.fromRow && row <= range.toRow) return undefined; unsettled.push(node) }
      filled++
      last = row
    }
    if (last > filled * sparsest + fewestRows) return undefined
    for (const node of unsettled) this.#changed.add(node)
    return new ColumnIndex(last, (row) => { const node = nodeAt(row); return node?.settled === true ? node.value : null }, date1904)
  }
}
