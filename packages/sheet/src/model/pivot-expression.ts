import type { Scalar } from './cell.ts'
import type { ColumnKey } from './ids.ts'
import type { PivotExpression } from './pivot-parts.ts'

export const fieldsOfMeasure = (expression: PivotExpression): readonly ColumnKey[] => [
  ...new Set(expression.program.flatMap((op) => (typeof op === 'object' && 'column' in op ? [op.column] : []))),
]

export function formulaOf(expression: PivotExpression, field: (column: ColumnKey) => string | undefined): string {
  const stack: string[] = []
  for (const op of expression.program) {
    if (typeof op === 'string') {
      const right = stack.pop(),
        left = stack.pop()
      stack.push(`(${left}${op}${right})`)
    } else if ('value' in op) stack.push(String(op.value))
    else stack.push('[' + (field(op.column) ?? '?').replace(/['[\]#@]/g, "'$&") + ']')
  }
  return stack[0] ?? ''
}

function numeric(value: Scalar): number | Extract<Scalar, object> {
  if (value === null) return 0
  if (typeof value === 'number' || typeof value === 'object') return value
  return { error: '#VALUE!' }
}
export function evaluateMeasure(expression: PivotExpression, at: (field: ColumnKey) => Scalar): Scalar {
  const stack: Scalar[] = []
  for (const op of expression.program) {
    if (typeof op === 'object') stack.push('column' in op ? at(op.column) : op.value)
    else {
      const right = numeric(stack.pop() ?? null),
        left = numeric(stack.pop() ?? null)
      if (typeof left !== 'number') return left
      if (typeof right !== 'number') return right
      if (op === '/' && right === 0) return { error: '#DIV/0!' }
      const value = op === '+' ? left + right : op === '-' ? left - right : op === '*' ? left * right : left / right
      if (!Number.isFinite(value)) return { error: '#NUM!' }
      stack.push(value)
    }
  }
  return stack[0] ?? null
}
