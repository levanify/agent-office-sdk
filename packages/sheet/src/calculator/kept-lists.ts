import type { Scalar } from '../model/cell.ts'
import { Block } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { RustCells } from './rust-cells.ts'

export type ListSize = Pick<Block, 'rows' | 'columns'>
export interface WrittenList extends ListSize {
  readonly write: number
  readonly undone: number
}
interface Copy extends WrittenList {
  readonly block: Block
}
export class KeptLists {
  readonly #copies = new Map<CellNode, Copy>()
  readonly #blocks = new Map<CellNode, Block>()
  #rust: RustCells | undefined
  readonly shareWith = (rust: RustCells | undefined): void => {
    this.#rust = rust
  }
  #inRust(node: CellNode): WrittenList | undefined {
    return node.kind === 'spilling' ? this.#rust?.listAt(node) : undefined
  }
  sizeOf(node: CellNode): ListSize | undefined {
    return this.#inRust(node) ?? this.#blocks.get(node)
  }
  has(node: CellNode): boolean {
    return this.sizeOf(node) !== undefined
  }
  get(node: CellNode): Block | undefined {
    const list = this.#inRust(node),
      known = this.#copies.get(node)
    if (list === undefined || this.#rust === undefined) return this.#blocks.get(node)
    if (known?.write === list.write && known.undone === list.undone) return known.block
    const { rows, columns } = list,
      values: Scalar[] = []
    for (let r = 0; r < rows; r++)
      for (let c = 0; c < columns; c++) values.push(this.#rust.peek(node.sheet, node.row + r, node.column + c))
    const block = new Block(rows, columns, values)
    this.#copies.set(node, { ...list, block })
    return block
  }
  readonly keep = (node: CellNode, list: Block | undefined): void => {
    if (node.kind === 'spilling') this.#rust?.forgetList(node)
    this.#copies.delete(node)
    if (list === undefined) this.#blocks.delete(node)
    else this.#blocks.set(node, list)
  }
  clear(): void {
    this.#blocks.clear()
    this.#copies.clear()
  }
}
