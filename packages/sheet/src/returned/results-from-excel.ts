import { Schema } from 'effect'
import { calculatorOf } from '../calculator/calculate.ts'
import type { PlacedCell } from '../calculator/calculate.ts'
import { Step } from '../changing/step.ts'
import { sameScalar } from '../file/cell-values.ts'
import type { Cell, Scalar } from '../model/cell.ts'
import type { SheetPair } from './structure.ts'
import { trioOf } from './parts-that-differ.ts'
import type { Taking } from './taking.ts'
const readStep = Schema.decodeUnknownSync(Step)

const isNoAnswer = (result: Cell['result']): boolean => result === undefined || result.state === 'missing',
  isNotAvailable = (value: Scalar): boolean => typeof value === 'object' && value?.error === '#N/A'
const lastOf = (cell: Cell | undefined): Scalar | undefined =>
  cell?.result !== undefined && 'lastKnown' in cell.result ? cell.result.lastKnown : undefined
const answerOf = (cell: Cell | undefined): Scalar | undefined =>
  cell?.result === undefined || !('value' in cell.result) ? undefined : cell.result.value
interface Found extends PlacedCell {
  readonly value: Scalar
}
export function takeResults(taking: Taking, pairs: readonly SheetPair[]): void {
  taking.calculate()
  const found = pairs.flatMap((pair): readonly Found[] => {
    const all = trioOf(taking, pair),
      list: Found[] = []
    if (all === undefined) return list
    const { mine, gave, came } = all
    for (const [row, cells] of mine.filledRows)
      for (const [column, { formula, result }] of cells) {
        if (formula === undefined || result?.state === 'calculated') continue
        const r = mine.rows.positionOf(row) ?? 0,
          c = mine.columns.positionOf(column) ?? 0,
          at = (sheet: typeof came): Cell | undefined => {
            const y = sheet.rows.keyAt(r),
              x = sheet.columns.keyAt(c)
            return y === undefined || x === undefined ? undefined : sheet.cell(y, x)
          }
        const now = at(came),
          before = at(gave),
          value = answerOf(now)
        if (
          now?.formula === undefined ||
          (now.formula.kind !== formula.kind && formula.kind === 'data_table') ||
          value === undefined ||
          value === null ||
          (isNoAnswer(result) && isNotAvailable(value)) ||
          (result !== undefined && 'value' in result && sameScalar(result.value, value)) ||
          (before?.formula !== undefined && sameAnswer(answerOf(before) ?? lastOf(before), value))
        )
          continue
        list.push({ sheet: mine.id, row, column, value })
      }
    return list
  })
  if (found.length === 0) return
  const steps = (list: readonly (Found & { readonly reads?: string })[]): readonly Step[] =>
    [...Map.groupBy(list, (f) => f.sheet)].map(([sheet, cells]) =>
      readStep({
        do: 'results',
        sheet,
        cells: cells.map(({ row, column, value, reads }) => ({
          row,
          column,
          value,
          ...(reads === undefined ? {} : { reads }),
        })),
      }),
    )
  taking.trial('putBack', { steps: steps(found) })
  taking.calculate()
  const calculator = calculatorOf(taking.mine.reader)
  taking.steps(
    steps(
      found.flatMap((f) => {
        const reads = calculator?.savedAnswer(f)?.reads
        return reads === undefined ? [] : [{ ...f, reads }]
      }),
    ),
    'Results that Excel calculated',
  )
}
const sameAnswer = (a: Scalar | undefined, b: Scalar): boolean => a !== undefined && sameScalar(a, b)
