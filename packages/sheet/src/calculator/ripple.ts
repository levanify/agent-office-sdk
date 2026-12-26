import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'

interface Until {
  readonly most: number | undefined
  readonly isFull: () => boolean
}
const whole: Until = { most: undefined, isFull: () => false }
export class Ripple {
  readonly #cells: Cells
  #round = 0
  constructor(cells: Cells) {
    this.#cells = cells
  }
  from(seeds: Iterable<CellNode>, take: (node: CellNode) => void): void {
    const round = ++this.#round,
      waiting: CellNode[] = []
    const reach = (node: CellNode): void => {
      if (node.round !== round) {
        node.round = round
        waiting.push(node)
      }
    }
    for (const seed of seeds) reach(seed)
    for (let i = 0; i < waiting.length; i++) {
      const node = waiting[i]
      if (node === undefined) break
      take(node)
      for (const user of node.users) reach(user)
      this.#over(node.at.sheet, node.at.row, node.at.column, round, reach)
    }
  }
  within(seeds: Iterable<CellNode>, most: number | undefined): readonly CellNode[] | undefined {
    const round = ++this.#round,
      found: CellNode[] = [],
      isFull = (): boolean => most !== undefined && found.length > most
    const reach = (node: CellNode): void => {
      if (node.round === round) return
      node.round = round
      found.push(node)
    }
    for (const seed of seeds) reach(seed)
    for (let i = 0; i < found.length && !isFull(); i++) {
      const node = found[i]
      if (node === undefined) break
      for (const user of node.users) reach(user)
      this.#over(node.at.sheet, node.at.row, node.at.column, round, reach, { most, isFull })
    }
    return isFull() ? undefined : found
  }
  spreading(): (node: CellNode, reach: (node: CellNode) => void) => void {
    const round = ++this.#round
    return (node, reach) => {
      for (const user of node.users) reach(user)
      this.#over(node.at.sheet, node.at.row, node.at.column, round, reach)
    }
  }
  next(node: CellNode): readonly CellNode[] {
    return [...new Set([...node.users, ...this.overlooking(node.at.sheet, node.at.row, node.at.column)])]
  }
  overlooking(sheet: number, row: number, column: number): readonly CellNode[] {
    const found = new Set<CellNode>()
    this.#over(sheet, row, column, ++this.#round, (node) => {
      found.add(node)
    })
    return [...found]
  }
  #over(
    sheet: number,
    row: number,
    column: number,
    round: number,
    reach: (node: CellNode) => void,
    { most, isFull }: Until = whole,
  ): void {
    this.#cells.watched(sheet)?.over(row, column, round, (watched) => {
      for (const user of watched.users) reach(user)
    })
    const { rust } = this.#cells
    if (rust === undefined || isFull()) return
    const enough = most === undefined ? undefined : Math.floor(most) * 2 + 2,
      listed = rust.dependents(sheet, row, column, enough)
    for (const all of enough === undefined || listed.length < enough ? [listed] : [listed, undefined])
      for (const at of all ?? rust.dependents(sheet, row, column)) {
        const user = this.#cells.at(at.sheet, at.row, at.column)
        if (user !== undefined) reach(user)
        if (isFull()) return
      }
  }
}
