import { Result } from 'effect'
import type { CellReply } from '@office/core'
import { sameScalar } from '../calculator/agreeing.ts'
import { referencesIn } from '../calculator/formula-text.ts'
import { reading } from '../calculator/formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from '../calculator/formula-tree.ts'
import { iterationAt } from '../calculator/iteration-at.ts'
import { signWork, workFor } from '../calculator/operators.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import { hidesFormula } from '../model/hidden-formula.ts'
import { placeOfCell } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellAt, withRangeAccess, type Spot } from './cell-reply.ts'
import { cellName } from './places.ts'

type Evaluation = NonNullable<CellReply['evaluation']>
type Reason = 'limit' | 'restricted' | 'not_current' | 'unsupported' | 'cycle'
type Step = Extract<Evaluation, { readonly state: 'complete' }>['steps'][number]
type Operand = Exclude<Scalar, string>
type Result = Operand | Reason

function blocked(book: WorkbookReader, at: Spot): Reason | undefined {
  const { sheet } = at,
    row = sheet.rows.keyAt(at.row),
    column = sheet.columns.keyAt(at.column)
  if (row === undefined || column === undefined) return 'unsupported'
  const cell = sheet.cell(row, column),
    place: string = placeOfCell(sheet.id, row, column)
  if (
    sheet.visibility !== 'visible' ||
    sheet.rowSizes.get(row)?.hidden === true ||
    sheet.columnSizes.get(column)?.hidden === true ||
    (cell !== undefined && hidesFormula(book, sheet, cell.style)) ||
    withRangeAccess(book, at, { state: 'empty' }, undefined).rangeAccess === 'denied' ||
    book.margin.links.some((link) => link.at === place)
  )
    return 'restricted'
  if (iterationAt(book, sheet, at) !== undefined) return 'cycle'
  if ((cell?.formula !== undefined || cell?.spilledFrom !== undefined) && cell.result?.state !== 'calculated')
    return 'not_current'
  return undefined
}

const unavailable = (reason: Reason): Evaluation => ({ state: 'unavailable', reason })
export function expressionSteps(book: WorkbookReader, at: Spot): Evaluation | undefined {
  const cell = cellAt(at),
    formula = cell?.formula
  if (formula === undefined) return undefined
  const reason = blocked(book, at)
  if (reason !== undefined) return unavailable(reason)
  if (formula.kind === 'array' || formula.kind === 'data_table' || book.calculation.precisionAsShown)
    return unavailable('unsupported')
  const refs = referencesIn(formula),
    steps: Step[] = []
  const habits = { date1904: book.calculation.date1904, textIsZero: at.sheet.parts.oldFormulaRules === true }
  const emit = (step: Step & { readonly result: Operand }): Result => {
    if (steps.length === 64) return 'limit'
    steps.push(step)
    return step.result
  }
  const input = (index: number): Result => {
    const ref = refs[index]
    if (!ref || ref.shape !== 'cell' || ref.lastSheet !== undefined) return 'unsupported'
    const sheet = ref.sheet === undefined ? at.sheet : book.sheet(ref.sheet)
    const row = sheet?.rows.positionOf(ref.area.fromRow),
      column = sheet?.columns.positionOf(ref.area.fromColumn)
    if (!sheet || row === undefined || column === undefined) return 'unsupported'
    if (sheet.id === at.sheet.id && row === at.row && column === at.column) return 'cycle'
    const spot = { sheet, row, column },
      hidden = blocked(book, spot)
    if (hidden !== undefined) return hidden
    const result = shownValue(cellAt(spot))
    return typeof result === 'string'
      ? 'unsupported'
      : emit({ operation: 'read', at: cellName(sheet, row, column), result })
  }
  const evaluate = (tree: Tree, last = false): Result => {
    switch (tree.kind) {
      case 'value':
        return typeof tree.value === 'string' ? 'unsupported' : tree.value
      case 'reference':
        return input(tree.at)
      case 'group':
        return evaluate(tree.of)
      case 'plus':
      case 'minus':
      case 'percent': {
        const value = evaluate(tree.of)
        if (typeof value === 'string') return value
        const operation = tree.kind === 'plus' ? 'positive' : tree.kind === 'minus' ? 'negate' : 'percent'
        const result =
          operation === 'positive' ? value : signWork(habits, (n) => (operation === 'negate' ? 0 - n : n / 100))(value)
        return typeof result === 'string' ? 'unsupported' : emit({ operation, input: value, result })
      }
      case 'operation': {
        let left = evaluate(tree.first)
        for (const [index, { right: operand, by }] of tree.rest.entries()) {
          if (typeof left === 'string') return left
          if (by === '&') return 'unsupported'
          const right = evaluate(operand)
          if (typeof right === 'string') return right
          const result = workFor(by, last && index === tree.rest.length - 1, habits)(left, right)
          if (typeof result === 'string') return 'unsupported'
          left = emit({ operation: by, left, right, result })
        }
        return left
      }
      case 'apply':
      case 'array':
      case 'call':
      case 'intersection':
      case 'name':
      case 'omitted':
      case 'range':
      case 'single':
      case 'spilled':
      case 'spot':
      case 'table':
      case 'union':
        return 'unsupported'
    }
  }
  const given = reading((): Evaluation => {
    const tokens = tokensOf(formula)
    if (tokens.length > 256) return unavailable('limit')
    const result = evaluate(treeFrom(tokens), true)
    if (typeof result === 'string') return unavailable(result)
    if (!sameScalar(result, shownValue(cell))) return unavailable('not_current')
    if (steps.length === 0) steps.push({ operation: 'value', result })
    return { state: 'complete', steps }
  })
  return Result.getOrElse(given, () => unavailable('unsupported'))
}
