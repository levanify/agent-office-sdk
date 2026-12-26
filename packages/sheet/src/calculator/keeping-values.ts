import type { Scalar } from '../model/cell.ts'
import { agree, sameScalar } from './agreeing.ts'
import { steps, type CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Evaluation } from './evaluation.ts'
import type { StartingValue } from './moved-results.ts'
import type { Before } from './saved-answers.ts'

export const hasMoved = (node: CellNode, was: Before | undefined): boolean =>
  was !== undefined && node.step === steps.done && (was.state !== node.state || !sameScalar(was.value, node.value))
export function keepCertain(evaluation: Evaluation, certain: (node: CellNode) => boolean): void {
  for (const [node, was] of evaluation.before)
    if (
      certain(node) &&
      (!agree(was.value, node.value) || (was.state === 'calculated' && node.state !== 'calculated'))
    ) {
      node.value = was.value
      node.state = was.state
    }
}
export function keepUncertain(
  evaluation: Evaluation,
  uncertain: ReadonlyMap<CellNode, Scalar>,
  reached: ReadonlySet<CellNode>,
): void {
  for (const [node, value] of uncertain)
    if (reached.has(node) && node.state === 'out_of_date' && sameScalar(node.value, value)) {
      node.state = 'may_be_old'
      evaluation.remember([node])
    }
}
export const placedValues = (
  cells: Cells,
  values: readonly StartingValue[],
): readonly (readonly [CellNode, Scalar])[] =>
  values.flatMap((cell) => {
    const node = cells.placed(cell)
    return node === undefined ? [] : [[node, cell.value] as const]
  })
