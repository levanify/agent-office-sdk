import type { Formula, Reference } from '../model/cell.ts'
import { cutLists, passesWhole, wholeInputs } from './array-inputs.data.ts'
import { fitsCount, readsRange, takeAt, takesOne } from './call.ts'
import { readStored } from './formula-stored.ts'
import { Unreadable, type SheetWords } from './formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from './formula-tree.ts'
import { functionNamed } from './function-list.ts'
import { namedIn, type Naming, type NamingSheet } from './named-in.ts'
import { wholeTable, type TableWords } from './table-words.ts'

interface Around {
  readonly arrays: boolean
  readonly words: ReadonlyMap<string, boolean>
  readonly names: readonly string[]
}
const deepestNames = 20,
  firstRanked = 14
export const givesBlock = (tree: Tree, book: Naming, sheet: NamingSheet, references: readonly Reference[]): boolean =>
  new Shape(book, sheet, references).needsArrays(tree)

class Shape {
  readonly #book: Naming
  readonly #sheet: NamingSheet
  readonly #references: readonly Reference[]
  #lifted = 0
  constructor(book: Naming, sheet: NamingSheet, references: readonly Reference[]) {
    this.#book = book
    this.#sheet = sheet
    this.#references = references
  }
  needsArrays(tree: Tree): boolean {
    return this.many(tree, { arrays: false, words: new Map(), names: [] }) || this.#lifted > 0
  }
  many(tree: Tree, around: Around): boolean {
    switch (tree.kind) {
      case 'value':
      case 'omitted':
      case 'spot':
        return false
      case 'reference':
        return this.#references[tree.at]?.shape !== 'cell'
      case 'array':
      case 'spilled':
      case 'range':
      case 'apply':
        return true
      case 'group':
        return this.many(tree.of, around)
      case 'single':
        this.many(tree.of, { ...around, arrays: true })
        return false
      case 'minus':
      case 'plus':
      case 'percent':
        return this.#lift(this.many(tree.of, around), around)
      case 'operation': {
        const all = [tree.first, ...tree.rest.map((r) => r.right)].map((t) => this.many(t, around))
        return this.#lift(all.includes(true), around)
      }
      case 'intersection':
        return (
          tree.of.every((t) => this.many(t, around)) &&
          (['rows', 'columns'] as const).some((side) => tree.of.every((t) => this.#isLong(t, side)))
        )
      case 'union':
        return false
      case 'name':
        return (
          (tree.sheet === undefined ? around.words.get(tree.name.toLowerCase()) : undefined) ??
          this.#named(tree.name, around, tree.sheet)
        )
      case 'table':
        return this.#table(tree.table, tree.words)
      case 'call':
        return this.#call(tree.name, tree.inputs, around)
    }
  }
  #lift(many: boolean, around: Around): boolean {
    if (many && !around.arrays) this.#lifted++
    return many
  }
  #call(name: string, inputs: readonly Tree[], around: Around): boolean {
    if (name === 'LET') return this.#let(inputs, around)
    const f = functionNamed(name)
    if (name === 'LAMBDA') return this.#lambda(inputs, around)
    if (f === undefined)
      return (
        around.words.has(name.toLowerCase()) ||
        namedIn(this.#book, { name, sheet: undefined }, this.#sheet.id) !== undefined
      )
    if (inputs.length > f.most || f.takes.length + f.again.length === 0) return f.gives === 'block'
    const inside = { ...around, arrays: around.arrays && passesWhole.has(f.name) },
      whole = { ...around, arrays: wholeInputs.has(f.name) }
    const shapes = inputs.map((input, i) => {
        const take = takeAt(f, i)
        return { take, many: this.many(input, take.startsWith('array') ? whole : inside) }
      }),
      first = shapes[0]?.many === true
    if (cutLists.has(f.name))
      this.#lift(
        shapes.slice(1).some(({ many }) => many),
        inside,
      )
    if (
      shapes.some(({ take, many }) => /^(number|strict|text|truth|value\b)/.test(take) && this.#lift(many, inside)) ||
      shapes.some(({ take, many }) => take.startsWith('later') && many)
    )
      return true
    if (inputs.some((input, i) => readsRange(f, i) && this.#severalRanges(input, inside)))
      return this.#lift(true, inside)
    if (f.gives === 'one') return false
    if (f.gives === 'block')
      return f.takes[0] === 'range??'
        ? this.#lift(first, around)
        : name === 'TRANSPOSE'
          ? this.#lift(true, inside)
          : true
    if (name === 'TRIMRANGE') return first
    if (name === 'INDEX') return first && (inputs.length === 1 || inputs.slice(1).some((t) => !isWhole(t)))
    if (name === 'AGGREGATE')
      return shapes[3]?.many === true && !(inputs[0]?.kind === 'value' && Number(inputs[0].value) < firstRanked)
    return (
      name === 'OFFSET' &&
      [inputs[3], inputs[4]].some((size, i) =>
        size === undefined || size.kind === 'omitted'
          ? first && this.#isLong(inputs[0], i === 0 ? 'rows' : 'columns')
          : !(size.kind === 'value' && size.value === 1),
      )
    )
  }
  #severalRanges(tree: Tree, around: Around): boolean {
    if (tree.kind === 'group') return this.#severalRanges(tree.of, around)
    const f = tree.kind === 'call' ? functionNamed(tree.name) : undefined
    return (
      tree.kind === 'call' &&
      f?.gives === 'range' &&
      f.looks === 'elsewhere' &&
      fitsCount(f, tree.inputs.length) &&
      tree.inputs.some((input, i) => takesOne(f, i) && this.many(input, { ...around, arrays: true }))
    )
  }
  #isLong(tree: Tree | undefined, side: 'rows' | 'columns'): boolean {
    if (tree?.kind === 'group') return this.#isLong(tree.of, side)
    const reference = tree?.kind === 'reference' ? this.#references[tree.at] : undefined
    return (
      reference === undefined ||
      reference.shape === (side === 'rows' ? 'columns' : 'rows') ||
      (side === 'rows'
        ? reference.area.fromRow !== reference.area.toRow
        : reference.area.fromColumn !== reference.area.toColumn)
    )
  }
  #let(trees: readonly Tree[], around: Around): boolean {
    const words = new Map(around.words)
    for (let i = 0; i + 1 < trees.length; i += 2) {
      const named = trees[i],
        value = trees[i + 1]
      if (named?.kind === 'name' && value !== undefined)
        words.set(named.name.toLowerCase(), this.many(value, { arrays: false, names: around.names, words }))
    }
    const last = trees.at(-1)
    return last !== undefined && this.many(last, { arrays: false, names: around.names, words })
  }
  #lambda(trees: readonly Tree[], around: Around): boolean {
    const words = new Map(around.words),
      last = trees.at(-1)
    for (const named of trees.slice(0, -1)) if (named.kind === 'name') words.set(named.name.toLowerCase(), true)
    if (last !== undefined) this.many(last, { arrays: false, names: around.names, words })
    return true
  }
  #named(name: string, around: Around, sheet?: SheetWords): boolean {
    const found = namedIn(this.#book, { name, sheet }, this.#sheet.id),
      wanted = `${sheet?.first ?? ''}|${name.toLowerCase()}`
    if (found === 'no such sheet') return false
    if (found === undefined) return sheet === undefined && this.#table(name, wholeTable, false)
    if (around.names.includes(wanted) || around.names.length > deepestNames) return false
    const parts = readStored(found.means.text)
    try {
      return new Shape(
        this.#book,
        this.#sheet,
        parts.filter((p) => typeof p !== 'string'),
      ).many(treeFrom(tokensOf({ kind: 'dynamic', parts, area: undefined })), {
        arrays: true,
        words: new Map(),
        names: [...around.names, wanted],
      })
    } catch (problem) {
      if (problem instanceof Unreadable) return false
      throw problem
    }
  }
  #table(name: string, { rows, from, to }: TableWords, unknown = true): boolean {
    const wanted = name.toLowerCase(),
      table = this.#book.sheets.flatMap((s) => s.parts.tables).find((t) => t.name.toLowerCase() === wanted),
      wide = from === undefined ? (table?.columns.length ?? 2) > 1 : from !== to
    return table === undefined && !unknown
      ? false
      : wide || rows.length !== 1 || rows[0] === 'all' || rows[0] === 'data'
  }
}
const isWhole = (tree: Tree): boolean => tree.kind === 'value' && typeof tree.value === 'number' && tree.value >= 1
export function spillsIn(formula: Formula, book: Naming, sheet: NamingSheet): boolean {
  try {
    return givesBlock(
      treeFrom(tokensOf(formula)),
      book,
      sheet,
      formula.parts.filter((p) => typeof p !== 'string'),
    )
  } catch (problem) {
    if (problem instanceof Unreadable) return false
    throw problem
  }
}
