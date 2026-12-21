import type { Desk } from '../values/desk.ts'
import { Range } from '../values/value.ts'
import type { Cells } from './cells.ts'
import { referencesIn } from './formula-text.ts'
import { tokensOf, treeFrom, type Tree } from './formula-tree.ts'

function comparison(tree: Tree, operand = false): boolean {
  if (tree.kind === 'group') return comparison(tree.of, operand)
  if (tree.kind === 'operation') {
    if (!operand && !['=', '<>', '<', '>', '<=', '>='].includes(tree.rest[0].by)) return false
    return comparison(tree.first, true) && tree.rest.every(({ by, right }) => by !== '&' && comparison(right, true))
  }
  if (!operand) return false
  if (tree.kind === 'plus' || tree.kind === 'minus' || tree.kind === 'percent') return comparison(tree.of, true)
  return tree.kind === 'reference' || tree.kind === 'value'
}

export function testRecords(desk: Desk, cells: Cells, criteria: Range, row: number, column: number, count: number) {
  const node = cells.at(criteria.sheet, criteria.fromRow + row, criteria.fromColumn + column)
  const program = node?.program
  if (node === undefined || program?.pattern === undefined) return undefined
  const formula = cells.cellOf(node)?.formula
  if (formula?.kind !== 'plain') return undefined
  const tokens = tokensOf(formula)
  desk.spend(tokens.length)
  if (!comparison(treeFrom(tokens))) return undefined
  const inputs: Range[] = []
  for (const [index, ref] of referencesIn(formula).entries()) {
    const start = program.references[index]
    if (ref.shape !== 'cell' || !(start instanceof Range)) return undefined
    const end = start.fromRow + (ref.fixed.fromRow ? 0 : count - 1)
    const watched = desk.range(start.sheet, start.fromRow, start.fromColumn, end, start.fromColumn)
    if (!(watched instanceof Range)) return undefined
    inputs.push(watched)
  }
  if (inputs.length === 0) return undefined
  const { run } = program.pattern
  return (offset: number): boolean => {
    desk.spend(tokens.length)
    const references = inputs.map((range) => desk.read(range, range.single ? 0 : offset, 0))
    return run({ references, words: undefined }) === true
  }
}
