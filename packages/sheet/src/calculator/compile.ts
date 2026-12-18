import type { Desk } from '../values/desk.ts'
import { Block, Lambda, LeftOut, Range, Several, failed, failures, type Value } from '../values/value.ts'
import { callOf, takesOne, fitsCount, type Frame, type Run, type Words } from './call.ts'
import type { SheetWords } from './formula-tokens.ts'
import type { Operator, Tree } from './formula-tree.ts'
import { functionNamed } from './function-list.ts'
import { signWork, workFor, type Habits } from './operators.ts'
import { isMany, spread } from './spreading.ts'
import type { TableWords } from './table-words.ts'

export interface Workplace extends Desk, Habits {
  readonly named: (name: string, sheet: SheetWords | undefined) => Value | undefined
  readonly tableNamed: (table: string, words: TableWords) => Value
  readonly spotNamed: (text: string, sheet: SheetWords | undefined) => Value
  readonly spilledFrom: (value: Value) => Value
  readonly deeper: (run: () => Value) => Value
}
interface Scope { readonly arrays: boolean; readonly words: readonly string[]; readonly last: boolean }

export const compile = (tree: Tree, arrays: boolean, place: Workplace): Run => new Compiler(place).run(tree, { arrays, words: [], last: true })

function holdsList(tree: Tree): boolean {
  if (tree.kind === 'array') return true
  if (tree.kind === 'group' || tree.kind === 'minus' || tree.kind === 'plus' || tree.kind === 'percent') return holdsList(tree.of)
  if (tree.kind === 'operation') return holdsList(tree.left) || holdsList(tree.right)
  const f = tree.kind === 'call' ? functionNamed(tree.name) : undefined
  return tree.kind === 'call' && f !== undefined && tree.inputs.length <= f.most && f.takes.length + f.again.length > 0 && tree.inputs.some((input, i) => takesOne(f, i) && holdsList(input))
}

class Compiler {
  readonly #place: Workplace
  constructor(place: Workplace) { this.#place = place }
  run(tree: Tree, scope: Scope): Run {
    const place = this.#place, inner = { ...scope, last: false }
    switch (tree.kind) {
      case 'value': { const { value } = tree; return () => value }
      case 'omitted': { const nothing = new LeftOut(); return () => nothing }
      case 'array': { const block = new Block(tree.rows.length, tree.rows[0]?.length ?? 0, tree.rows.flat()); return () => block }
      case 'group': return this.run(tree.of, inner)
      case 'reference': { const { at } = tree; return (frame) => frame.references[at] ?? failures.reference }
      case 'spot': { const { text, sheet } = tree; return () => place.spotNamed(text, sheet) }
      case 'table': { const { table, words } = tree; return () => place.tableNamed(table, words) }
      case 'name': return this.#name(tree.name, tree.sheet, scope)
      case 'spilled': { const of = this.run(tree.of, inner); return (frame) => place.spilledFrom(of(frame)) }
      case 'single': { const of = this.run(tree.of, { ...inner, arrays: false }); return (frame) => place.one(of(frame)) }
      case 'plus': return this.run(tree.of, inner)
      case 'minus': return this.#signed(tree.of, inner, (n) => 0 - n)
      case 'percent': return this.#signed(tree.of, inner, (n) => n / 100)
      case 'range': return this.#joined(tree.left, tree.right, inner, (a, b) => a.sheet !== b.sheet ? failures.value : place.range(a.sheet, Math.min(a.fromRow, b.fromRow), Math.min(a.fromColumn, b.fromColumn), Math.max(a.toRow, b.toRow), Math.max(a.toColumn, b.toColumn)))
      case 'intersection': return this.#joined(tree.left, tree.right, inner, overlap)
      case 'union': { const left = this.run(tree.left, inner), right = this.run(tree.right, inner); return (frame) => united(left(frame), right(frame)) }
      case 'operation': return this.#operation(tree.by, tree.left, tree.right, scope)
      case 'call': return this.#call(tree.name, tree.inputs, inner)
      case 'apply': { const what = this.run(tree.what, inner), inputs = tree.inputs.map((t) => this.run(t, inner)); return (frame) => this.#applied(what(frame), inputs, frame) }
    }
  }
  #signed(of: Tree, scope: Scope, change: (n: number) => number): Run {
    const run = this.run(of, scope), place = this.#place, work = signWork(place, change)
    const lists = holdsList(of)
    return (frame) => { const v = run(frame); return scope.arrays && isMany(v) || lists && v instanceof Block ? spread(place, [place.block(v)], ([x]) => work(x ?? null)) : work(place.one(v)) }
  }
  #operation(by: Operator, leftTree: Tree, rightTree: Tree, scope: Scope): Run {
    const inner = { ...scope, last: false }, left = this.run(leftTree, inner), right = this.run(rightTree, inner), place = this.#place, work = workFor(by, scope.last, place)
    if (!scope.arrays && !holdsList(leftTree) && !holdsList(rightTree)) return (frame) => work(place.one(left(frame)), place.one(right(frame)))
    const taken = (value: Value): Value => scope.arrays || value instanceof Block ? value : place.one(value)
    return (frame) => {
      const a = taken(left(frame)), b = taken(right(frame))
      return isMany(a) || isMany(b) ? spread(place, [blockOf(place, a), blockOf(place, b)], ([x, y]) => work(x ?? null, y ?? null)) : work(place.one(a), place.one(b))
    }
  }
  #joined(leftTree: Tree, rightTree: Tree, scope: Scope, join: (a: Range, b: Range) => Value): Run {
    const left = this.run(leftTree, scope), right = this.run(rightTree, scope)
    return (frame) => {
      const a = left(frame), b = right(frame)
      return a instanceof Range && b instanceof Range ? join(a, b) : failed(a) ? a : failed(b) ? b : failures.value
    }
  }
  #name(name: string, sheet: SheetWords | undefined, scope: Scope): Run {
    const lower = name.toLowerCase(), place = this.#place
    if (sheet === undefined && scope.words.includes(lower)) return (frame) => wordIn(frame.words, lower)
    return () => place.named(name, sheet) ?? failures.name
  }
  #call(name: string, trees: readonly Tree[], scope: Scope): Run {
    const place = this.#place, lower = name.toLowerCase()
    if (name === 'LET') return this.#let(trees, scope)
    if (name === 'LAMBDA') return this.#lambda(trees, scope)
    const f = functionNamed(name)
    if (f !== undefined) {
      if (!fitsCount(f, trees.length)) return () => failures.value
      const fixed = f.takes.length
      return callOf(f, trees.map((t, i) => this.run(t, (f.takes[Math.min(i, fixed - 1)] ?? '').startsWith('array') ? { ...scope, arrays: true } : scope)), scope.arrays ? 'every' : trees.some(holdsList) ? 'lists' : 'none', place)
    }
    const inputs = trees.map((t) => this.run(t, scope)), word = scope.words.includes(lower)
    return (frame) => {
      const what = word ? wordIn(frame.words, lower) : place.named(name, undefined)
      return what instanceof Lambda ? this.#applied(what, inputs, frame) : what === undefined ? place.onlyExcelKnows() : failed(what) ? what : failures.reference
    }
  }
  #applied(what: Value, inputs: readonly Run[], frame: Frame): Value {
    return what instanceof Lambda ? this.#place.deeper(() => what.run(inputs.map((run) => run(frame)))) : failed(what) ? what : failures.reference
  }
  #let(trees: readonly Tree[], scope: Scope): Run {
    const steps: { readonly name: string; readonly run: Run }[] = []
    let words = scope.words
    for (let i = 0; i + 1 < trees.length; i += 2) {
      const named = trees[i], value = trees[i + 1]
      if (named?.kind !== 'name' || value === undefined) return () => failures.name
      steps.push({ name: named.name.toLowerCase(), run: this.run(value, { ...scope, words }) })
      words = [...words, named.name.toLowerCase()]
    }
    const last = trees.at(-1)
    if (trees.length < 3 || trees.length % 2 === 0 || last === undefined) return () => failures.value
    const body = this.run(last, { ...scope, words })
    return (frame) => {
      let now = frame
      for (const { name, run } of steps) now = { references: frame.references, words: { name, value: run(now), rest: now.words } }
      return body(now)
    }
  }
  #lambda(trees: readonly Tree[], scope: Scope): Run {
    const last = trees.at(-1), names = trees.slice(0, -1).map((t) => t.kind === 'name' ? t.name.toLowerCase() : undefined)
    if (last === undefined || names.includes(undefined)) return () => failures.value
    const bound = names.filter((n) => n !== undefined), body = this.run(last, { ...scope, arrays: true, words: [...scope.words, ...bound] })
    return (frame) => new Lambda(bound.length, bound.length, (inputs) => body({ references: frame.references, words: bound.reduce((rest: Words | undefined, name, i) => ({ name, value: inputs[i] ?? null, rest }), frame.words) }))
  }
}
const blockOf = (place: Workplace, value: Value): Block => isMany(value) ? place.block(value) : new Block(1, 1, [place.one(value)])
function wordIn(words: Words | undefined, name: string): Value {
  for (let w = words; w !== undefined; w = w.rest) if (w.name === name) return w.value
  return failures.name
}
function overlap(a: Range, b: Range): Value {
  const fromRow = Math.max(a.fromRow, b.fromRow), fromColumn = Math.max(a.fromColumn, b.fromColumn), toRow = Math.min(a.toRow, b.toRow), toColumn = Math.min(a.toColumn, b.toColumn)
  return a.sheet !== b.sheet ? failures.value : fromRow > toRow || fromColumn > toColumn ? failures.null : new Range(a.sheet, fromRow, fromColumn, toRow, toColumn)
}
function united(a: Value, b: Value): Value {
  if (failed(a)) return a
  if (failed(b)) return b
  const parts = [a, b].flatMap((v) => v instanceof Range ? [v] : v instanceof Several ? v.ranges : [])
  return parts.length < 2 ? failures.value : new Several(parts)
}
export const looksUp = (tree: Tree): readonly Tree[] => {
  switch (tree.kind) {
    case 'value': case 'omitted': case 'array': case 'reference': return []
    case 'spot': case 'table': case 'name': return [tree]
    case 'spilled': return [tree]
    case 'group': case 'single': case 'plus': case 'minus': case 'percent': return looksUp(tree.of)
    case 'range': return [tree]
    case 'intersection': case 'union': case 'operation': return [...looksUp(tree.left), ...looksUp(tree.right)]
    case 'apply': return tree.inputs.flatMap(looksUp)
    case 'call': return functionNamed(tree.name)?.looks === 'elsewhere' ? [tree, ...tree.inputs.flatMap(looksUp)] : tree.inputs.flatMap(looksUp)
  }
}
