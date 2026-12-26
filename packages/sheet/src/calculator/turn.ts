import type { CellNode } from './cell-node.ts'

const usual = 20,
  betweenLooks = 32
export class Turn {
  readonly #longer = new Map<CellNode, number>()
  #until = Number.POSITIVE_INFINITY
  #hasStopped = false
  get hasStopped(): boolean {
    return this.#hasStopped
  }
  isOver(): boolean {
    return this.#until !== Number.POSITIVE_INFINITY && Date.now() >= this.#until
  }
  begin(node: CellNode | undefined): void {
    const own = node === undefined ? undefined : this.#longer.get(node)
    if (own !== undefined) this.#until = Date.now() + own
    else if (this.#until === Number.POSITIVE_INFINITY || this.isOver()) this.#until = Date.now() + usual
  }
  never(): void {
    this.#until = Number.POSITIVE_INFINITY
    this.#longer.clear()
  }
  stops(count: number): boolean {
    if (count % betweenLooks !== 0 || !this.isOver()) return false
    this.#hasStopped = true
    return true
  }
  leaves(node: CellNode): void {
    if (!this.#hasStopped) return
    this.#hasStopped = false
    this.#longer.set(node, (this.#longer.get(node) ?? usual) * 2)
  }
  without(work: () => void): void {
    const until = this.#until
    this.#until = Number.POSITIVE_INFINITY
    work()
    this.#until = until
  }
}
