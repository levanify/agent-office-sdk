import { neverOver, type IsOver } from '@office/core'
import type { CellNode } from './cell-node.ts'

const betweenLooks = 32
export class Turn {
  readonly #longer = new Map<CellNode, number>()
  #isOver = neverOver
  #sure = 0
  #hasStopped = false
  get hasStopped(): boolean {
    return this.#hasStopped
  }
  isOver(): boolean {
    return this.#isOver()
  }
  endsWhen(isOver: IsOver): void {
    this.#isOver = isOver
    this.#longer.clear()
  }
  begin(node: CellNode | undefined): void {
    this.#sure = node === undefined || this.#longer.size === 0 ? 0 : (this.#longer.get(node) ?? 0)
  }
  stops(count: number): boolean {
    if (this.#sure > 0) this.#sure--
    else if (count % betweenLooks === 0 && this.#isOver()) this.#hasStopped = true
    return this.#hasStopped
  }
  leaves(node: CellNode): void {
    if (!this.#hasStopped) return
    this.#hasStopped = false
    this.#longer.set(node, (this.#longer.get(node) ?? betweenLooks) * 2)
  }
  whole(work: () => void): void {
    const isOver = this.#isOver
    this.#isOver = neverOver
    work()
    this.#isOver = isOver
  }
}
