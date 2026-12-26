import { mostRows } from '../model/ids.ts'
import type { CellNode } from './cell-node.ts'
import type { CellAt } from './rust-answers.ts'

interface Left {
  readonly owner: CellNode
  readonly to: number
}
export interface Extent {
  readonly rows: number
  readonly columns: number
}
export class LeftSaved {
  readonly #rows = new Map<number, readonly Left[]>()
  readonly leave = (owner: CellNode, { rows, columns }: Extent): void => {
    for (let row = owner.row; row < owner.row + rows; row++) {
      const key = owner.sheet * mostRows + row
      this.#rows.set(key, [...(this.#rows.get(key) ?? []), { owner, to: owner.column + columns }])
    }
  }
  has({ sheet, row, column }: CellAt, isOwned: (owner: CellNode) => boolean): boolean {
    const left = this.#rows.size === 0 ? undefined : this.#rows.get(sheet * mostRows + row)
    return left?.some(({ owner, to }) => column >= owner.column && column < to && isOwned(owner)) === true
  }
  clear(): void {
    this.#rows.clear()
  }
}
