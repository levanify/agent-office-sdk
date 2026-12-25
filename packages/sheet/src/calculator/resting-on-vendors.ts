import type { CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import { vendorsIn } from './vendor-functions.ts'
import type { Workings } from './workings.ts'

const nobody: readonly string[] = []
export class RestingOnVendors {
  #found: ReadonlyMap<CellNode, readonly string[]> = new Map()
  #at: Workings | undefined
  #round = -1
  readonly under = (
    node: CellNode,
    workings: Workings,
    { round, onlyExcelCells: onlyExcel }: Pick<Evaluation, 'round' | 'onlyExcelCells'>,
  ): readonly string[] => {
    if (!node.relies || onlyExcel.size === 0) return nobody
    if (this.#at !== workings || this.#round !== round) {
      this.#at = workings
      this.#round = round
      this.#found = resting(workings, onlyExcel)
    }
    return this.#found.get(node) ?? nobody
  }
}
function resting(
  { cells, ripple }: Workings,
  onlyExcel: ReadonlySet<CellNode>,
): ReadonlyMap<CellNode, readonly string[]> {
  const from = new Map<string, Set<CellNode>>(),
    found = new Map<CellNode, readonly string[]>()
  for (const node of onlyExcel) {
    const formula = cells.cellOf(node)?.formula
    if (formula === undefined) continue
    for (const source of vendorsIn(formula)) {
      const known = from.get(source)
      if (known === undefined) from.set(source, new Set([node]))
      else known.add(node)
    }
  }
  for (const [source, own] of [...from].sort(([a], [b]) => (a < b ? -1 : 1))) {
    const alone = [source]
    ripple.from(own, (node) => {
      if (own.has(node) || !node.calculates) return
      const others = found.get(node)
      found.set(node, others === undefined ? alone : [...others, source])
    })
  }
  return found
}
