import type { Formula, Reference } from '../model/cell.ts'
import type { DefinedName } from '../model/workbook.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import { rangesIn, type Value } from '../values/value.ts'
import type { CellNode, Pattern, Program } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { compile, type Workplace } from './compile.ts'
import { loadFormula, referencesIn } from './formula-text.ts'
import { Unreadable } from './formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from './formula-tree.ts'
import { referencesOf, resolved, type Move } from './resolving.ts'
import { asksIn, bindsWords, depthOf, looksUp, mentionsIn, pointsElsewhere } from './mentions.ts'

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
const treeOf = (formula: Formula): Tree | undefined => {
  try {
    return treeFrom(tokensOf(formula))
  } catch (problem) {
    if (problem instanceof Unreadable) return undefined
    throw problem
  }
}
export class Patterns {
  readonly #prepared = new WeakMap<FormulaShape, Program>()
  readonly #known = new Map<string, { readonly pattern: Pattern | undefined }>()
  readonly find = (key: string): { readonly pattern: Pattern | undefined } | undefined => this.#known.get(key)
  readonly keep = (key: string, pattern: Pattern | undefined): void => {
    this.#known.set(key, { pattern })
  }
  readonly prepared = (shape: FormulaShape, make: () => Program): Program => {
    const known = this.#prepared.get(shape) ?? make()
    this.#prepared.set(shape, known)
    return known
  }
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
  pattern(formula: Formula): Pattern | undefined {
    const arrays = formula.kind !== 'plain',
      key = (arrays ? 'array ' : 'plain ') + formula.parts.map((p) => (typeof p === 'string' ? p : mark)).join('')
    const known = this.#patterns.find(key)
    if (known !== undefined) return known.pattern
    const tree = treeOf(formula),
      lookups = tree === undefined ? [] : looksUp(tree)
    const made =
      tree === undefined
        ? undefined
        : {
            run: compile(tree, arrays, this.#place),
            lookups: lookups.map((t) => compile(t, true, this.#place)),
            words: lookups.length > 0 && bindsWords(tree),
            depth: depthOf(tree),
            asks: asksIn(tree),
            mentions: mentionsIn(tree),
            pointsElsewhere: pointsElsewhere(tree),
          }
    this.#patterns.keep(key, made)
    return made
  }
  program(shape: FormulaShape, node: CellNode): Program {
    return this.#patterns.prepared(shape, () => ({
      pattern: shape.kind === 'data_table' ? undefined : this.pattern(shape.at(node.at.rowKey, node.at.columnKey)),
      shape,
      given: undefined,
    }))
  }
  readonly referencesOf = (node: CellNode): readonly Value[] => referencesOf(this.#cells, node)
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
