import type { Formula } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { Pattern, Program } from './cell-node.ts'
import { compile, type Workplace } from './compile.ts'
import { Unreadable } from './formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from './formula-tree.ts'
import { asksIn, bindsWords, depthOf, looksUp, mentionsIn, pointsElsewhere, readsNames } from './mentions.ts'

type Compiled = Pick<Pattern, 'run' | 'lookups'>
export const mostCompiled = 20_000
const none: readonly never[] = []
const orNone = <T>(all: readonly T[]): readonly T[] => (all.length === 0 ? none : all)
export const treeOf = (formula: Formula): Tree | undefined => {
  try {
    return treeFrom(tokensOf(formula))
  } catch (problem) {
    if (problem instanceof Unreadable) return undefined
    throw problem
  }
}
class KeptPattern implements Pattern {
  readonly words: boolean
  readonly depth: number
  readonly asks: Pattern['asks']
  readonly mentions: Pattern['mentions']
  readonly pointsElsewhere: boolean
  readonly readsNames: boolean
  readonly #place: Workplace
  readonly #formula: () => Formula
  readonly #patterns: Patterns
  #compiled: Compiled | undefined
  constructor(tree: Tree, formula: () => Formula, place: Workplace, patterns: Patterns) {
    const lookups = looksUp(tree)
    this.words = lookups.length > 0 && bindsWords(tree)
    this.depth = depthOf(tree)
    this.asks = orNone(asksIn(tree))
    this.mentions = orNone(mentionsIn(tree))
    this.pointsElsewhere = pointsElsewhere(tree)
    this.readsNames = readsNames(tree)
    this.#place = place
    this.#formula = formula
    this.#patterns = patterns
  }
  get run(): Pattern['run'] {
    return this.#ready().run
  }
  get lookups(): Pattern['lookups'] {
    return this.#ready().lookups
  }
  forget(): void {
    this.#compiled = undefined
  }
  #ready(): Compiled {
    if (this.#compiled !== undefined) return this.#compiled
    const tree = treeOf(this.#formula())
    if (tree === undefined) throw new Error('A formula that was read before cannot be read again')
    return (this.#compiled = this.#compile(tree, looksUp(tree)))
  }
  #compile(tree: Tree, lookups: readonly Tree[]): Compiled {
    this.#patterns.compiled(this)
    return {
      run: compile(tree, this.#formula().kind !== 'plain', this.#place),
      lookups: orNone(lookups.map((t) => compile(t, true, this.#place))),
    }
  }
}
export class Patterns {
  readonly #prepared = new WeakMap<FormulaShape, Program>()
  readonly #known = new Map<string, Pattern | null>()
  #older: KeptPattern[] = []
  #newer: KeptPattern[] = []
  of(key: string, formula: Formula, again: () => Formula, place: Workplace): Pattern | undefined {
    const known = this.#known.get(key)
    if (known !== undefined) return known ?? undefined
    const tree = treeOf(formula),
      made = tree === undefined ? undefined : new KeptPattern(tree, again, place, this)
    this.#known.set(key, made ?? null)
    return made
  }
  compiled(pattern: KeptPattern): void {
    if (this.#newer.length >= mostCompiled / 2) {
      for (const one of this.#older) one.forget()
      this.#older = this.#newer
      this.#newer = []
    }
    this.#newer.push(pattern)
  }
  readonly prepared = (shape: FormulaShape, make: () => Program): Program => {
    const known = this.#prepared.get(shape) ?? make()
    this.#prepared.set(shape, known)
    return known
  }
}
