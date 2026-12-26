import type { FormulaPart } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { loadFormula } from './formula-text.ts'
import type { Workings } from './workings.ts'

const asks =
    /\b(?:INFO|FORMULATEXT)\s*\(|\bGET\.[A-Z.]+\s*\(|\bCELL\s*\(\s*(?!"(?:address|row|col|contents|type|protect|width|format|color|parentheses|prefix)")/i,
  otherBook = /\bCELL\s*\([^]*\[/i
const wordsOf = (text: string): readonly string[] => text.toLowerCase().split(/[^\p{L}\p{N}_.\\?]+/u)
const textOf = (parts: readonly FormulaPart[]): string => parts.map((p) => (typeof p === 'string' ? p : ' ')).join('')

function tellingThePlace(book: WorkbookReader, cells: Cells, nodes: readonly CellNode[]): readonly CellNode[] {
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
interface Ways {
  readonly again: (nodes: readonly CellNode[]) => void
  readonly write: (node: CellNode) => void
}
export function ownPlace(
  book: WorkbookReader,
  { ripple, cells }: Workings,
  all: readonly CellNode[],
  { again, write }: Ways,
): ReadonlySet<CellNode> {
  const telling = tellingThePlace(book, cells, all),
    reached = new Set<CellNode>(),
    once = new Set<CellNode>()
  const missing = (node: CellNode): void => {
    if (node.state === 'calculated') return
    node.state = 'missing'
    node.value = null
  }
  if (telling.length === 0) return reached
  ripple.from(telling, (node) => {
    if (node.calculates) reached.add(node)
  })
  const unanswered = [...reached].filter((node) => node.state !== 'calculated')
  ripple.from(unanswered, (node) => {
    if (node.calculates) once.add(node)
  })
  for (const node of once) missing(node)
  if (once.size > 0) again([...once])
  for (const node of reached) {
    missing(node)
    write(node)
  }
  return reached
}
