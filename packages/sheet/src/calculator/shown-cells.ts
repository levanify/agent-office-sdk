import type { Scalar } from '../model/cell.ts'
import { failures, type Block } from '../values/value.ts'
import { steps, type CellNode } from './cell-node.ts'

type Position = Pick<CellNode, 'row' | 'column'>
export function shownIn(block: Block, node: Position, owner: CellNode): Scalar {
  const down = node.row - owner.row,
    right = node.column - owner.column
  if (owner.kind === 'spilling') return down < block.rows && right < block.columns ? (block.at(down, right) ?? 0) : null
  const r = block.rows === 1 ? 0 : down,
    c = block.columns === 1 ? 0 : right
  return r < block.rows && c < block.columns ? (block.at(r, c) ?? 0) : failures.missing
}
export const listShownBy = (
  node: CellNode,
  owner: CellNode | undefined,
  block: Block | undefined,
): Block | undefined =>
  node.kind === 'shown' &&
  owner?.kind === 'spilling' &&
  owner.step === steps.done &&
  owner.usable &&
  block !== undefined &&
  node.row - owner.row < block.rows &&
  node.column - owner.column < block.columns
    ? block
    : undefined
