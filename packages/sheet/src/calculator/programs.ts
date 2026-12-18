import type { Formula, Reference } from '../model/cell.ts'
import type { DefinedName } from '../model/workbook.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import { Range, Several, failures, type Value } from '../values/value.ts'
import type { CellNode, Pattern, Program } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { compile, looksUp, type Workplace } from './compile.ts'
import { boxOfReference } from './formula-reference.ts'
import { loadFormula, referencesIn } from './formula-text.ts'
import { Unreadable } from './formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from './formula-tree.ts'

const mark = '\u0001'
export const programText = ({ kind, parts }: Formula): string => `${kind} ${parts.map((p) => typeof p === 'string' ? p : `${p.sheet ?? ''}:${p.lastSheet ?? ''}:${p.shape}:${p.area.fromRow}:${p.area.fromColumn}:${p.area.toRow}:${p.area.toColumn}`).join(mark)}`
export interface NamedFormula { readonly pattern: Pattern | undefined; readonly references: readonly Reference[]; readonly moves: boolean; readonly still: readonly Value[] }
const treeOf = (formula: Formula): Tree | undefined => {
  try { return treeFrom(tokensOf(formula)) } catch (problem) { if (problem instanceof Unreadable) return undefined; throw problem }
}
export const bindsWords = (tree: Tree): boolean => {
  switch (tree.kind) {
    case 'value': case 'omitted': case 'array': case 'reference': case 'spot': case 'table': case 'name': return false
    case 'group': case 'spilled': case 'single': case 'minus': case 'plus': case 'percent': return bindsWords(tree.of)
    case 'range': case 'intersection': case 'union': case 'operation': return bindsWords(tree.left) || bindsWords(tree.right)
    case 'apply': return bindsWords(tree.what) || tree.inputs.some(bindsWords)
    case 'call': return tree.name === 'LET' || tree.name === 'LAMBDA' || tree.inputs.some(bindsWords)
  }
}
interface Prepared { readonly pattern: Pattern | undefined; readonly references: readonly Reference[]; readonly text: string }
export class Patterns {
  readonly #prepared = new WeakMap<Formula, Prepared>()
  readonly #known = new Map<string, { readonly pattern: Pattern | undefined }>()
  readonly find = (key: string): { readonly pattern: Pattern | undefined } | undefined => this.#known.get(key)
  readonly keep = (key: string, pattern: Pattern | undefined): void => { this.#known.set(key, { pattern }) }
  readonly prepared = (formula: Formula, make: () => Prepared): Prepared => {
    const known = this.#prepared.get(formula) ?? make()
    this.#prepared.set(formula, known)
    return known
  }
}
export class Programs {
  readonly #cells: Cells
  readonly #place: Workplace
  readonly #patterns: Patterns
  constructor(cells: Cells, place: Workplace, patterns: Patterns) { this.#cells = cells; this.#place = place; this.#patterns = patterns }
  pattern(formula: Formula): Pattern | undefined {
    const arrays = formula.kind !== 'plain', key = (arrays ? 'array ' : 'plain ') + formula.parts.map((p) => typeof p === 'string' ? p : mark).join('')
    const known = this.#patterns.find(key)
    if (known !== undefined) return known.pattern
    const tree = treeOf(formula), lookups = tree === undefined ? [] : looksUp(tree)
    const made = tree === undefined ? undefined : { run: compile(tree, arrays, this.#place), lookups: lookups.map((t) => compile(t, true, this.#place)), words: lookups.length > 0 && bindsWords(tree) }
    this.#patterns.keep(key, made)
    return made
  }
  program(formula: Formula, node: CellNode): Program {
    const { pattern, text, references: written } = this.#patterns.prepared(formula, () => ({ pattern: formula.kind === 'data_table' ? undefined : this.pattern(formula), references: referencesIn(formula), text: programText(formula) })), references = written.map((r) => this.reference(r, node.at.sheet))
    for (const value of references) for (const range of value instanceof Range ? [value] : value instanceof Several ? value.ranges : []) this.#link(range, node)
    return { pattern, references, text }
  }
  #link(range: Range, node: CellNode): void {
    if (range.cell > 0) this.#cells.node(range.cell)?.addUser(node)
    else this.#cells.watched(range.sheet)?.watch(range).add(node)
  }
  unlink(program: Program, node: CellNode): void {
    for (const value of program.references) for (const range of value instanceof Range ? [value] : value instanceof Several ? value.ranges : []) {
      if (range.cell > 0) this.#cells.node(range.cell)?.dropUser(node)
      else this.#cells.watched(range.sheet)?.watch(range).remove(node)
    }
  }
  named(name: DefinedName): NamedFormula {
    const formula = { ...loadFormula(name.means), kind: 'dynamic' as const }, references = referencesIn(formula)
    const moves = references.some((r) => r.sheet === undefined || r.shape !== 'columns' && !(r.fixed.fromRow && r.fixed.toRow) || r.shape !== 'rows' && !(r.fixed.fromColumn && r.fixed.toColumn))
    return { pattern: this.pattern(formula), references, moves, still: moves ? [] : references.map((r) => this.reference(r, 0)) }
  }
  reference(reference: Reference, own: number, by?: { readonly down: number; readonly right: number }): Value {
    const first = reference.sheet === undefined ? own : this.#cells.numberOf(reference.sheet), last = reference.lastSheet === undefined ? first : this.#cells.numberOf(reference.lastSheet)
    if (first === undefined || last === undefined) return failures.reference
    if (first === last) return this.#on(reference, first, by)
    const ranges: Range[] = []
    for (let sheet = Math.min(first, last); sheet <= Math.max(first, last); sheet++) { const range = this.#on(reference, first, by, sheet); if (range instanceof Range) ranges.push(range); else return range }
    return new Several(ranges)
  }
  #on(reference: Reference, sheet: number, by: { readonly down: number; readonly right: number } | undefined, target = sheet): Range | typeof failures.reference {
    const on = this.#cells.sheet(sheet), box = on === undefined ? undefined : boxOfReference(on, reference)
    if (box === undefined) return failures.reference
    const { shape, fixed } = reference, wrap = (n: number, move: number, most: number): number => ((n + move - 1) % most + most) % most + 1
    const row = (n: number, still: boolean): number => by === undefined || still || shape === 'columns' ? n : wrap(n, by.down, mostRows), column = (n: number, still: boolean): number => by === undefined || still || shape === 'rows' ? n : wrap(n, by.right, mostColumns)
    const a = row(box.fromRow, fixed.fromRow), c = column(box.fromColumn, fixed.fromColumn)
    if (shape === 'cell') return new Range(target, a, c, a, c, by === undefined ? this.#cells.wanted(target, a, c)?.at.id ?? -1 : -1)
    const b = row(box.toRow, fixed.toRow), d = column(box.toColumn, fixed.toColumn)
    return new Range(target, Math.min(a, b), Math.min(c, d), Math.max(a, b), Math.max(c, d))
  }
}
