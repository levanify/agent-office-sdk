import type { FormulaPart } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { loadFormula } from './formula-text.ts'

const asks =
    /\b(?:INFO|FORMULATEXT)\s*\(|\bGET\.[A-Z.]+\s*\(|\bCELL\s*\(\s*(?!"(?:address|row|col|contents|type|protect|width|format|color|parentheses|prefix)")/i,
  otherBook = /\bCELL\s*\([^]*\[/i
const wordsOf = (text: string): readonly string[] => text.toLowerCase().split(/[^\p{L}\p{N}_.\\?]+/u)
const textOf = (parts: readonly FormulaPart[]): string => parts.map((p) => (typeof p === 'string' ? p : ' ')).join('')

export function tellingThePlace(book: WorkbookReader, cells: Cells, nodes: readonly CellNode[]): readonly CellNode[] {
  const names = new Map(book.names.map((n) => [n, textOf(loadFormula(n.means).parts)])),
    telling = new Set<string>(),
    known = new Map<string, boolean>()
  const tells = (text: string): boolean =>
    asks.test(text) || otherBook.test(text) || (telling.size > 0 && wordsOf(text).some((w) => telling.has(w)))
  for (let size = -1; size !== telling.size;) {
    size = telling.size
    for (const [name, text] of names) if (tells(text)) telling.add(name.name.toLowerCase())
  }
  const byShape = new Map<FormulaShape, boolean>()
  return nodes.filter((node) => {
    const { shape } = node.program ?? {},
      before = shape === undefined ? undefined : byShape.get(shape)
    if (before !== undefined) return before
    const formula = cells.cellOf(node)?.formula
    if (formula === undefined) return false
    const text = textOf(formula.parts),
      answer = known.get(text) ?? tells(text)
    known.set(text, answer)
    if (shape !== undefined) byShape.set(shape, answer)
    return answer
  })
}
