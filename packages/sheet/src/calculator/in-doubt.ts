import { kindBefore, type CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import { load } from './loaded-cell.ts'
import { hasNamedVendor } from './vendor-functions.ts'
import type { Workings } from './workings.ts'

export function cellsInDoubt({ cells, ripple }: Workings, evaluation: Evaluation): readonly CellNode[] {
  const again: CellNode[] = [],
    unknown = [...evaluation.onlyExcelCells].filter(
      (n) => n.state === 'saved' && !hasNamedVendor(cells.cellOf(n)?.formula),
    )
  if (unknown.length === 0) return []
  ripple.from(unknown, (node) => {
    if (!node.calculates) return
    load(node, cells.cellOf(node))
    again.push(node)
  })
  for (const node of again) node.kind = kindBefore(node)
  for (const node of unknown) node.state = 'may_be_old'
  return again
}
export const hasNoRoom = (node: CellNode, { spills }: Workings, { onlyExcelCells }: Evaluation): boolean =>
  node.kind === 'spilling' && !spills.fits(node) && node.usable && !onlyExcelCells.has(node)
export const hasGrown = (node: CellNode, { spills }: Workings, { blockOf, crampedOf }: Evaluation): boolean =>
  node.kind === 'spilling' && crampedOf(node) === undefined && blockOf(node) !== undefined && !spills.fits(node)
