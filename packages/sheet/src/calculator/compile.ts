import { standsInForGoogle, versionedFunction } from './named-in.ts'
import type { NonEmpty } from '@office/core'
import { Block, Lambda, LeftOut, Range, Several, failed, failures, type Value } from '../values/value.ts'
import { callOf, fitsCount, readsOnlyOne, takeAt, takesOne, type Frame, type Run, type Words } from './call.ts'
import type { SheetWords } from './formula-tokens.ts'
import type { Operand, Tree } from './formula-tree.ts'
import { functionGiven, functionIn, functionsStacked } from './function-inputs.ts'
import { functionNamed } from './function-list.ts'
import type { Bench } from './shared-steps.ts'
import { signWork, weighing, workFor, type Habits } from './operators.ts'
import { isMany, spread } from './spreading.ts'
import type { TableWords } from './table-words.ts'

export interface Workplace extends Bench, Habits {
  readonly named: (name: string, sheet: SheetWords | undefined) => Value | undefined
  readonly tableNamed: (table: string, words: TableWords) => Value
  readonly spotNamed: (text: string, sheet: SheetWords | undefined) => Value
  readonly spilledFrom: (value: Value) => Value
  readonly deeper: (run: () => Value) => Value
}
interface Scope {
  readonly arrays: boolean
  readonly words: readonly string[]
  readonly last: boolean
}

export const compile = (tree: Tree, arrays: boolean, place: Workplace, words: readonly string[] = []): Run =>
  new Compiler(place).run(tree, { arrays, words, last: true })

function holdsList(tree: Tree, computed = true): boolean {
  if (tree.kind === 'array') return true
  if (tree.kind === 'group' || tree.kind === 'minus' || tree.kind === 'plus' || tree.kind === 'percent')
    return holdsList(tree.of, computed)
  if (tree.kind === 'operation')
    return holdsList(tree.first, computed) || tree.rest.some((r) => holdsList(r.right, computed))
  if (tree.kind !== 'call') return false
  const f = functionNamed(tree.name)
  if (f === undefined || !fitsCount(f, tree.inputs.length)) return false
  return (
    (computed && f.gives === 'block') ||
    tree.inputs.some((input, i) => takesOne(f, i) && holdsList(input, computed && f.gives !== 'range'))
  )
}

class Compiler {
  readonly #place: Workplace
  constructor(place: Workplace) {
    this.#place = place
  }
  run(tree: Tree, scope: Scope): Run {
    const place = this.#place,
      inner = { ...scope, last: false }
    switch (tree.kind) {
      case 'value': {
        const { value } = tree
        return () => value
      }
      case 'omitted': {
        const nothing = new LeftOut()
        return () => nothing
      }
      case 'array': {
        const block = new Block(tree.rows.length, tree.rows[0]?.length ?? 0, tree.rows.flat())
        return () => block
      }
      case 'group':
        return this.run(tree.of, inner)
      case 'reference': {
        const { at } = tree
        return (frame) => frame.references.at(at) ?? failures.reference
      }
      case 'spot': {
        const { text, sheet } = tree
        return () => place.spotNamed(text, sheet)
      }
      case 'table': {
        const { table, words } = tree
        return () => place.tableNamed(table, words)
      }
      case 'name':
        return this.#name(tree.name, tree.sheet, scope)
      case 'spilled': {
        const of = this.run(tree.of, inner)
        return (frame) => place.spilledFrom(of(frame))
      }
      case 'single': {
        const of = this.run(tree.of, { ...inner, arrays: false })
        return (frame) => place.one(of(frame))
      }
      case 'plus':
        return this.run(tree.of, inner)
      case 'minus':
        return this.#signed(tree.of, inner, (n) => 0 - n)
      case 'percent':
        return this.#signed(tree.of, inner, (n) => n / 100)
      case 'range':
        return this.#joined(tree.of, inner, (a, b) =>
          a.sheet !== b.sheet
            ? failures.value
            : place.range(
                a.sheet,
                Math.min(a.fromRow, b.fromRow),
                Math.min(a.fromColumn, b.fromColumn),
                Math.max(a.toRow, b.toRow),
                Math.max(a.toColumn, b.toColumn),
              ),
        )
      case 'intersection':
        return this.#joined(tree.of, inner, overlap)
      case 'union': {
        const all = tree.of.map((t) => this.run(t, inner))
        return (frame) => united(all.map((run) => run(frame)))
      }
      case 'operation':
        return this.#operation(tree.first, tree.rest, scope)
      case 'call':
        return this.#call(tree.name, tree.inputs, inner)
      case 'apply': {
        const what = this.run(tree.what, inner),
          inputs = tree.inputs.map((t) => this.run(t, inner))
        return (frame) => this.#applied(what(frame), inputs, frame)
      }
    }
  }
  #signed(of: Tree, scope: Scope, change: (n: number) => number): Run {
    const run = this.run(of, scope),
      place = this.#place,
      work = signWork(place, change)
    const lists = holdsList(of)
    return (frame) => {
      const v = run(frame)
      return (scope.arrays && isMany(v)) || (lists && v instanceof Block)
        ? spread(place, place.block(v), undefined, work)
        : work(place.one(v))
    }
  }
  #operation(firstTree: Tree, rest: NonEmpty<Operand>, scope: Scope): Run {
    const inner = { ...scope, last: false },
      place = this.#place
    const operand = (tree: Tree): Run => {
      if (tree.kind === 'reference' && !scope.arrays) return this.#one(tree.at)
      const run = this.run(tree, inner)
      if (scope.arrays) return run
      const list = holdsList(tree)
      return (frame) => {
        const value = run(frame)
        return list && value instanceof Block ? value : place.one(value)
      }
    }
    const first = operand(firstTree)
    const steps = rest.map(({ by, right }, i) => ({
      run: operand(right),
      by: `${by}${scope.last && i === rest.length - 1 ? '!' : ''}`,
      work: weighing(by, workFor(by, scope.last && i === rest.length - 1, place), place),
    }))
    return (frame) => {
      let so: Value = first(frame)
      for (const { run, by, work } of steps) {
        const right = run(frame)
        if (isMany(so) || isMany(right)) {
          const a = blockOf(place, so),
            b = blockOf(place, right),
            make = (): Block => spread(place, a, b, work, by)
          so = by.startsWith('&')
            ? make()
            : place.steps.of(place, `${by}${place.textIsZero ? 'z' : ''}${place.date1904 ? 'd' : ''}`, [a, b], make)
        } else so = work(place.one(so), place.one(right))
      }
      return so
    }
  }
  #one(at: number): Run {
    const place = this.#place
    return ({ references }) => references.one?.(at) ?? place.one(references.at(at) ?? failures.reference)
  }
  #joined([first, ...rest]: NonEmpty<Tree>, scope: Scope, join: (a: Range, b: Range) => Value): Run {
    const left = this.run(first, scope),
      others = rest.map((t) => this.run(t, scope)),
      both = (a: Value, b: Value): Value =>
        a instanceof Range && b instanceof Range ? join(a, b) : failed(a) ? a : failed(b) ? b : failures.value
    return (frame) => others.reduce((a, run) => both(a, run(frame)), left(frame))
  }
  #name(name: string, sheet: SheetWords | undefined, scope: Scope): Run {
    const lower = name.toLowerCase(),
      place = this.#place
    if (sheet === undefined && scope.words.includes(lower)) return (frame) => wordIn(frame.words, lower)
    return () => place.named(name, sheet) ?? failures.name
  }
  #call(name: string, trees: readonly Tree[], scope: Scope): Run {
    const place = this.#place,
      lower = name.toLowerCase()
    if (name === 'LET') return this.#let(trees, scope)
    if (name === 'LAMBDA') return this.#lambda(trees, scope)
    const f = functionNamed(name)
    if (f !== undefined) {
      if (!fitsCount(f, trees.length)) return () => failures.value
      return callOf(
        f,
        trees.map((tree, i) =>
          tree.kind === 'reference' && !scope.arrays && readsOnlyOne(f, i)
            ? this.#one(tree.at)
            : this.#input(name, trees, i, takeAt(f, i).startsWith('array') ? { ...scope, arrays: true } : scope),
        ),
        scope.arrays ? 'every' : trees.some((tree) => holdsList(tree)) ? 'lists' : 'none',
        place,
      )
    }
    const inputs = trees.map((_, i) => this.#input(name, trees, i, scope)),
      word = scope.words.includes(lower)
    return (frame) => {
      const what = word ? wordIn(frame.words, lower) : place.named(name, undefined)
      return what instanceof Lambda
        ? this.#applied(what, inputs, frame)
        : what === undefined
          ? versionedFunction(name) || standsInForGoogle(name)
            ? failures.name
            : place.onlyExcelKnows()
          : failed(what)
            ? what
            : failures.reference
    }
  }
  #input(called: string, trees: readonly Tree[], at: number, scope: Scope): Run {
    const tree = trees[at],
      stacked = functionsStacked(called, trees, at)
    if (tree === undefined) return () => failures.value
    if (stacked !== undefined) return this.#stack(stacked, scope)
    return functionGiven(called, trees, at) === undefined ? this.run(tree, scope) : this.#function(tree, scope)
  }
  #stack(trees: readonly Tree[], scope: Scope): Run {
    const runs = trees.map((tree) => ({
      called: functionIn(tree) ?? '',
      run: functionIn(tree) === undefined ? this.run(tree, scope) : this.#function(tree, scope),
    }))
    return (frame) => {
      const several = runs.flatMap(({ called, run }) => {
          const lambda = run(frame)
          return lambda instanceof Lambda ? [{ called, lambda }] : []
        }),
        first = several[0]?.lambda
      return first === undefined || several.length < runs.length
        ? failures.value
        : new Lambda(first.least, first.most, first.run, several)
    }
  }
  #function(tree: Tree, scope: Scope): Run {
    const f = functionNamed(functionIn(tree) ?? '')
    if (f === undefined || tree.kind !== 'name' || scope.words.includes(tree.name.toLowerCase()))
      return this.run(tree, scope)
    const place = this.#place,
      ready = new Map<number, Run>(),
      calling = (count: number): Run => {
        const known =
          ready.get(count) ??
          callOf(
            f,
            Array.from({ length: count }, (_, i) => (frame: Frame) => frame.references.at(i) ?? null),
            'every',
            place,
          )
        ready.set(count, known)
        return known
      },
      lambda = new Lambda(f.least, f.most, (inputs) =>
        fitsCount(f, inputs.length) ? calling(inputs.length)({ references: inputs, words: undefined }) : failures.value,
      )
    return () => place.named(tree.name, undefined) ?? lambda
  }
  #applied(what: Value, inputs: readonly Run[], frame: Frame): Value {
    return what instanceof Lambda
      ? this.#place.deeper(() => what.run(inputs.map((run) => run(frame))))
      : failed(what)
        ? what
        : failures.reference
  }
  #let(trees: readonly Tree[], scope: Scope): Run {
    const steps: { readonly name: string; readonly run: Run }[] = []
    let words = scope.words
    for (let i = 0; i + 1 < trees.length; i += 2) {
      const named = trees[i],
        value = trees[i + 1]
      if (named?.kind !== 'name' || value === undefined) return () => failures.name
      steps.push({ name: named.name.toLowerCase(), run: this.#input('LET', trees, i + 1, { ...scope, words }) })
      words = [...words, named.name.toLowerCase()]
    }
    const last = trees.at(trees.length % 2 === 0 ? -2 : -1)
    if (trees.length < 2 || last === undefined) return () => failures.value
    const body = this.run(last, { ...scope, words })
    return (frame) => {
      let now = frame
      for (const { name, run } of steps)
        now = { references: frame.references, words: { name, value: run(now), rest: now.words } }
      return body(now)
    }
  }
  #lambda(trees: readonly Tree[], scope: Scope): Run {
    const last = trees.at(-1),
      names = trees.slice(0, -1).map((t) => (t.kind === 'name' ? t.name.toLowerCase() : undefined))
    if (last === undefined || names.includes(undefined)) return () => failures.value
    const bound = names.filter((n) => n !== undefined),
      least = trees.slice(0, -1).findLastIndex((t) => t.kind === 'name' && t.optional !== true) + 1,
      body = this.run(last, { ...scope, arrays: true, words: [...scope.words, ...bound] })
    return (frame) =>
      new Lambda(least, bound.length, (inputs) => {
        this.#place.spend(4)
        return body({
          references: frame.references,
          words: bound.reduce(
            (rest: Words | undefined, name, i) => ({
              name,
              value: i < inputs.length ? (inputs[i] ?? null) : new LeftOut(),
              rest,
            }),
            frame.words,
          ),
        })
      })
  }
}
const blockOf = (place: Workplace, value: Value): Block =>
  isMany(value) ? place.block(value) : new Block(1, 1, [place.one(value)])
function wordIn(words: Words | undefined, name: string): Value {
  for (let w = words; w !== undefined; w = w.rest) if (w.name === name) return w.value
  return failures.name
}
function overlap(a: Range, b: Range): Value {
  const fromRow = Math.max(a.fromRow, b.fromRow),
    fromColumn = Math.max(a.fromColumn, b.fromColumn),
    toRow = Math.min(a.toRow, b.toRow),
    toColumn = Math.min(a.toColumn, b.toColumn)
  return a.sheet !== b.sheet
    ? failures.value
    : fromRow > toRow || fromColumn > toColumn
      ? failures.null
      : new Range(a.sheet, fromRow, fromColumn, toRow, toColumn)
}
function united(all: readonly Value[]): Value {
  const wrong = all.find(failed)
  return (
    wrong ??
    (all.every((v) => v instanceof Range || v instanceof Several)
      ? new Several(all.flatMap((v) => (v instanceof Range ? [v] : v instanceof Several ? v.ranges : [])))
      : failures.value)
  )
}
