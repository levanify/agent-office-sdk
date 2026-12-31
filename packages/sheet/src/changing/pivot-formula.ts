import { Result } from 'effect'
import { refuse, type Refusal } from '@office/core'
import { lower } from '@office/draw'
import { reading, tokensIn } from '../calculator/formula-tokens.ts'
import { treeFrom, type Tree } from '../calculator/formula-tree.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { PivotExpression } from '../model/pivot-parts.ts'
import { amount, words } from './lasting.ts'

interface Requested {
  readonly name: string
  readonly scope: PivotExpression['scope']
  readonly formula: string
}
export function pivotFormula(table: Table, { name, scope, formula }: Requested): PivotExpression | Refusal<'invalid'> {
  const program: PivotExpression['program'][number][] = []
  const fields = new Map(table.columns.map((c) => [lower(c.name), c.column]))
  if (fields.has(lower(name))) return refuse('invalid', 'Give the calculation a name distinct from every source column')
  function visit(tree: Tree): boolean {
    if (
      tree.kind === 'table' &&
      tree.table === '' &&
      tree.words.rows.length === 0 &&
      tree.words.from !== undefined &&
      tree.words.to === tree.words.from
    ) {
      const column = fields.get(lower(tree.words.from))
      if (column === undefined) return false
      program.push({ column })
    } else if (tree.kind === 'value' && typeof tree.value === 'number' && Number.isFinite(tree.value))
      program.push({ value: amount(tree.value) })
    else if (tree.kind === 'group' || tree.kind === 'plus') return visit(tree.of)
    else if (tree.kind === 'minus') {
      program.push({ value: amount(0) })
      if (!visit(tree.of)) return false
      program.push('-')
    } else if (tree.kind === 'operation') {
      if (!visit(tree.first)) return false
      for (const { by, right } of tree.rest) {
        if ((by !== '+' && by !== '-' && by !== '*' && by !== '/') || !visit(right)) return false
        program.push(by)
      }
    } else return false
    return true
  }
  const tree = Result.getOrUndefined(reading(() => treeFrom(tokensIn(formula.trim().replace(/^=/, '')))))
  if (tree !== undefined) {
    const valid = visit(tree)
    if (program.length > 63) return refuse('invalid', 'Use at most 32 operands in a pivot calculation')
    if (valid && program.some((op) => typeof op === 'object' && 'column' in op))
      return { name: words(name), scope, program }
  }
  return refuse(
    'invalid',
    'Use source fields such as [Sales], numbers, parentheses and + - * /. A calculation cannot refer to itself or another calculation',
  )
}
