import { Range, type Block } from '../values/value.ts'
import type { Words } from './call.ts'
import { compile, type Workplace } from './compile.ts'
import type { Names } from './names.ts'
import type { Cells } from './cells.ts'
import { referencesIn } from './formula-text.ts'
import { referencesOf } from './resolving.ts'
import { tokensOf, treeFrom, type Tree } from './formula-tree.ts'

function comparison(tree: Tree, operand = false): boolean {
  if (tree.kind === 'group') return comparison(tree.of, operand)
  if (tree.kind === 'operation') {
    if (!operand && !['=', '<>', '<', '>', '<=', '>='].includes(tree.rest[0].by)) return false
    return comparison(tree.first, true) && tree.rest.every(({ by, right }) => by !== '&' && comparison(right, true))
  }
  if (!operand) return false
  if (tree.kind === 'plus' || tree.kind === 'minus' || tree.kind === 'percent') return comparison(tree.of, true)
  return tree.kind === 'reference' || tree.kind === 'value' || (tree.kind === 'name' && tree.sheet === undefined)
}

export function testRecords(
  desk: Workplace,
  cells: Cells,
  names: Names,
  criteria: Range,
  row: number,
  column: number,
  table: Block,
) {
  const node = cells.at(criteria.sheet, criteria.fromRow + row, criteria.fromColumn + column)
  const program = node?.program
  if (node === undefined || program?.pattern === undefined) return undefined
  const formula = cells.cellOf(node)?.formula
  if (formula?.kind !== 'plain') return undefined
  const tokens = tokensOf(formula)
  desk.spend(tokens.length)
  const tree = treeFrom(tokens)
  if (!comparison(tree)) return undefined
  const fields = new Map<string, number>()
  for (const mention of program.pattern.mentions) {
    if (mention.kind !== 'name') return undefined
    const name = mention.name.toLowerCase()
    if (fields.has(name)) continue
    if (names.find(name, undefined, node.at) !== undefined || names.table(name, node.at) !== undefined) return undefined
    desk.spend(table.columns)
    for (let field = 0; field < table.columns; field++) {
      const heading = table.at(0, field)
      if (typeof heading !== 'string' || heading.toLowerCase() !== name) continue
      if (fields.has(name)) return undefined
      fields.set(name, field)
    }
    if (!fields.has(name)) return undefined
  }
  const inputs: Range[] = []
  const references = referencesOf(cells, node)
  for (const [index, ref] of referencesIn(formula).entries()) {
    const start = references[index]
    if (ref.shape !== 'cell' || !(start instanceof Range)) return undefined
    const end = start.fromRow + (ref.fixed.fromRow ? 0 : table.rows - 2)
    const watched = desk.range(start.sheet, start.fromRow, start.fromColumn, end, start.fromColumn)
    if (!(watched instanceof Range)) return undefined
    inputs.push(watched)
  }
  if (inputs.length === 0 && fields.size === 0) return undefined
  const run = fields.size === 0 ? program.pattern.run : compile(tree, false, desk, [...fields.keys()])
  return (offset: number): boolean => {
    desk.spend(tokens.length * Math.max(1, fields.size))
    let words: Words | undefined
    for (const [name, index] of fields) words = { name, value: table.at(offset + 1, index), rest: words }
    const references = inputs.map((range) => desk.read(range, range.single ? 0 : offset, 0))
    return run({ references, words }) === true
  }
}
