import type { Scalar } from '../model/cell.ts'
import { largest } from '../model/extremes.ts'
import type { Desk } from '../values/desk.ts'
import { toTruth } from '../values/reading.ts'
import { Block, Lambda, Range, Several, failures, type Value } from '../values/value.ts'
import { mostCells, pick } from './spreading.ts'

const isWhole = ({ rows, columns, filled }: Block): boolean => filled.rows === rows && filled.columns === columns
function blockGiven(desk: Desk, isWanted: boolean, value: () => Value): Block | undefined {
  if (!isWanted) return new Block(1, 1, [null])
  const given = value()
  if (given instanceof Range || given instanceof Several || given instanceof Lambda) return undefined
  const block = desk.block(given)
  return isWhole(block) ? block : undefined
}
export function chosen(desk: Desk, tests: Block, yes: () => Value, no: () => Value): Block | undefined {
  const { rows, columns, values } = tests
  if (!isWhole(tests) || values.length > mostCells) return undefined
  desk.spend(values.length / 8)
  const truths = values.map(toTruth),
    whenTrue = blockGiven(desk, truths.includes(true), yes),
    whenFalse = blockGiven(desk, truths.includes(false), no)
  if (whenTrue === undefined || whenFalse === undefined) return undefined
  const down = largest([whenTrue.rows, whenFalse.rows], rows),
    across = largest([whenTrue.columns, whenFalse.columns], columns)
  if (down * across > mostCells) return desk.onlyExcelKnows()
  desk.spend((down * across) / 8)
  const found: Scalar[] = []
  for (let r = 0; r < down; r++)
    for (let c = 0; c < across; c++) {
      const y = rows === 1 ? 0 : r,
        x = columns === 1 ? 0 : c,
        truth = y < rows && x < columns ? (truths[y * columns + x] ?? null) : failures.missing
      found.push(truth === true ? pick(whenTrue, r, c) : truth === false ? pick(whenFalse, r, c) : truth)
    }
  return new Block(down, across, found)
}
