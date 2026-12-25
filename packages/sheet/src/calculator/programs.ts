import type { Formula, Reference, Scalar } from '../model/cell.ts'
import type { DefinedName } from '../model/workbook.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import { rangesIn, type Value } from '../values/value.ts'
import type { CellNode, Pattern, Program } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Workplace } from './compile.ts'
import { loadFormula, referencesIn } from './formula-text.ts'
import type { Patterns } from './patterns.ts'
import { ReferencesOf, referencesOf, resolved, type Move } from './resolving.ts'

const mark = '\u0001'
export const programText = ({ kind, parts }: Formula): string =>
  `${kind} ${parts.map((p) => (typeof p === 'string' ? p : `${p.sheet ?? ''}:${p.lastSheet ?? ''}:${p.shape}:${p.area.fromRow}:${p.area.fromColumn}:${p.area.toRow}:${p.area.toColumn}`)).join(mark)}`
export const textOf = ({ program, at }: CellNode): string =>
  program?.shape === undefined ? '' : programText(program.shape.at(at.rowKey, at.columnKey))
export interface NamedFormula {
  readonly pattern: Pattern | undefined
  readonly references: readonly Reference[]
  readonly moves: boolean
  readonly still: readonly Value[]
  readonly text: string
}
export class Programs {
  readonly #cells: Cells
  readonly #place: Workplace
  readonly #patterns: Patterns
  constructor(cells: Cells, place: Workplace, patterns: Patterns) {
    this.#cells = cells
    this.#place = place
    this.#patterns = patterns
  }
  pattern(formula: Formula, again: () => Formula = () => formula): Pattern | undefined {
    const key =
      (formula.kind === 'plain' ? 'plain ' : 'array ') +
      formula.parts.map((p) => (typeof p === 'string' ? p : mark)).join('')
    return this.#patterns.of(key, formula, again, this.#place)
  }
  program(shape: FormulaShape, node: CellNode): Program {
    const { rowKey, columnKey } = node.at,
      formula = (): Formula => shape.at(rowKey, columnKey)
    return this.#patterns.prepared(shape, () => ({
      pattern: shape.kind === 'data_table' ? undefined : this.pattern(formula(), formula),
      shape,
      given: undefined,
    }))
  }
  readonly referencesFor = (node: CellNode, read: (node: CellNode) => Scalar): ReferencesOf =>
    new ReferencesOf(this.#cells, node, read)
  link(node: CellNode): void {
    for (const range of rangesIn(referencesOf(this.#cells, node))) {
      if (range.cell > 0) this.#cells.node(range.cell)?.addUser(node)
      else this.#cells.watched(range.sheet)?.watch(range).add(node)
    }
  }
  unlink(node: CellNode): void {
    for (const range of rangesIn(referencesOf(this.#cells, node))) {
      if (range.cell > 0) this.#cells.node(range.cell)?.dropUser(node)
      else this.#cells.watched(range.sheet)?.watch(range).remove(node)
    }
  }
  named(name: DefinedName): NamedFormula {
    const formula = { ...loadFormula(name.means), kind: 'dynamic' as const },
      references = referencesIn(formula)
    const moves = references.some(
      (r) =>
        r.sheet === undefined ||
        (r.shape !== 'columns' && !(r.fixed.fromRow && r.fixed.toRow)) ||
        (r.shape !== 'rows' && !(r.fixed.fromColumn && r.fixed.toColumn)),
    )
    return {
      pattern: this.pattern(formula),
      references,
      moves,
      still: moves ? [] : references.map((r) => this.reference(r, 0)),
      text: programText(formula),
    }
  }
  readonly reference = (reference: Reference, own: number, by?: Move): Value =>
    resolved(this.#cells, reference, own, by)
}
