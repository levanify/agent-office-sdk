import type { Formula, Reference, Scalar } from '../model/cell.ts'
import { errorCodes } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { Box } from '../model/address.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { Range } from '../values/value.ts'
import type { Spot } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'
import { loadFormula } from './formula-text.ts'
import { fitsCount } from './call.ts'
import { functionGiven } from './function-inputs.ts'
import { functionNamed } from './function-list.ts'
import type { LentFunctions } from './lent-functions.ts'
import type { Tree } from './formula-tree.ts'
import { asksIn, type Mention } from './mentions.ts'
import { namedIn, standsInForGoogle } from './named-in.ts'
import type { NamedShape } from './named-shapes.ts'
import type { Names } from './names.ts'
import { treeOf } from './patterns.ts'
import { totalsAlongside, totalsRead } from './rust-totals.ts'

const operators: readonly string[] = ['+', '-', '*', '/', '^', '&', '=', '<>', '<', '>', '<=', '>='],
  codes = {
    value: 0,
    omitted: 1,
    reference: 2,
    minus: 3,
    percent: 4,
    operation: 5,
    call: 6,
    array: 7,
    single: 8,
    let: 9,
    word: 10,
    named: 11,
    lambda: 12,
    apply: 13,
    spilled: 14,
    lent: 15,
    twin: 16,
    again: 17,
  } as const,
  fixedRows = 5,
  fixedColumns = 10
export interface RustWords {
  readonly numberOf: (text: string) => number
  readonly functionNumber: (name: string) => number
}
export interface ShapeCode {
  readonly code: readonly number[]
  readonly isWhole: boolean
  readonly isList: boolean
  readonly named: NamedShape | undefined
}
type BoxedReference = Pick<Reference, 'fixed' | 'shape'> & { readonly box: Box }
type Encoded = readonly number[] | undefined
interface Scope {
  readonly base: number
  readonly words: ReadonlyMap<string, number>
  readonly last: boolean
}

const mostNames = 200,
  linesGiven: ReadonlyMap<string, number> = new Map([
    ['BYROW', 1],
    ['BYCOL', 1],
    ['GROUPBY', 1],
    ['REDUCE', 2],
    ['SCAN', 2],
    ['MAKEARRAY', 2],
  ])
export class ShapeEncoder {
  readonly #book: WorkbookReader
  readonly #cells: Cells
  readonly #desk: { readonly names: Names }
  readonly #words: RustWords
  readonly #numbers = new DataView(new ArrayBuffer(8))
  #references: (readonly number[])[] = []
  #slots = 0
  #mentions: Mention[] = []
  readonly #lent: LentFunctions
  constructor(
    book: WorkbookReader,
    cells: Cells,
    desk: { readonly names: Names },
    words: RustWords,
    lent: LentFunctions,
  ) {
    this.#lent = lent
    this.#book = book
    this.#cells = cells
    this.#desk = desk
    this.#words = words
  }
  #namesFollowed = 0
  #named = 0
  readonly #open = new Map<object, number>()
  codeOf(shape: FormulaShape, at: Spot, isPlainSheet: boolean): ShapeCode {
    this.#references = []
    this.#slots = 0
    this.#mentions = []
    this.#namesFollowed = 0
    this.#named = 0
    this.#open.clear()
    const formula = shape.at(at.rowKey, at.columnKey),
      isWhole = this.#own(formula, at),
      tree =
        isWhole && isPlainSheet && (formula.kind === 'plain' || formula.kind === 'dynamic')
          ? treeOf(formula)
          : undefined,
      body =
        tree === undefined || asksIn(tree).length > 0
          ? undefined
          : this.#encode(tree, at, { base: 0, words: new Map(), last: true })
    return {
      code: [
        formula.kind === 'dynamic' ? 1 : formula.kind === 'plain' ? 0 : 3,
        this.#references.length,
        ...this.#references.flat(),
        ...(body ?? []),
      ],
      isWhole: body !== undefined,
      isList: !fits(formula),
      named:
        this.#mentions.length === 0
          ? undefined
          : { mentions: this.#mentions, at, meaning: this.#desk.names.meaning(this.#mentions, at) },
    }
  }
  #own({ parts }: Formula, at: Spot): boolean {
    let isWhole = true
    for (const part of parts) {
      if (typeof part === 'string') continue
      const first = part.sheet === undefined ? -1 : this.#cells.numberOf(part.sheet),
        last = part.lastSheet === undefined ? first : this.#cells.numberOf(part.lastSheet)
      if (first === undefined || last === undefined) {
        isWhole = false
        continue
      }
      const on = this.#cells.sheet(first < 0 ? at.sheet : first),
        box = on === undefined ? undefined : boxOfReference(on, part)
      if (first !== last) isWhole = false
      if (box === undefined) {
        isWhole = false
        continue
      }
      for (let sheet = Math.min(first, last); sheet <= Math.max(first, last); sheet++)
        this.#references.push(this.#referenceCode({ ...part, box }, sheet, at))
    }
    return isWhole
  }
  #referenceCode({ box, fixed, shape }: BoxedReference, sheet: number, { row, column }: Spot): readonly number[] {
    const whole = shape === 'columns' ? fixedRows : shape === 'rows' ? fixedColumns : 0,
      marks =
        Number(fixed.fromRow) |
        (Number(fixed.fromColumn) << 1) |
        (Number(fixed.toRow) << 2) |
        (Number(fixed.toColumn) << 3) |
        whole
    return [
      sheet,
      marks,
      shape === 'columns' ? 1 : box.fromRow - ((marks & 1) === 0 ? row : 0),
      shape === 'rows' ? 1 : box.fromColumn - ((marks & 2) === 0 ? column : 0),
      shape === 'columns' ? mostRows : box.toRow - ((marks & 4) === 0 ? row : 0),
      shape === 'rows' ? mostColumns : box.toColumn - ((marks & 8) === 0 ? column : 0),
    ]
  }
  #scalar(value: Scalar): Encoded {
    if (value === null) return [0]
    if (typeof value === 'boolean') return [2, Number(value)]
    if (typeof value === 'string') return [3, this.#words.numberOf(value)]
    if (typeof value === 'object') return 'error' in value ? [4, errorCodes.indexOf(value.error)] : undefined
    this.#numbers.setFloat64(0, value, true)
    return [1, this.#numbers.getInt32(0, true), this.#numbers.getInt32(4, true)]
  }
  #encode(tree: Tree, at: Spot, scope: Scope): Encoded {
    const inside = { ...scope, last: false },
      after = (code: number, of: Tree): Encoded => join([[code], this.#encode(of, at, inside)])
    switch (tree.kind) {
      case 'value':
        return join([[codes.value], this.#scalar(tree.value)])
      case 'omitted':
        return [codes.omitted]
      case 'group':
      case 'plus':
        return this.#encode(tree.of, at, inside)
      case 'reference':
        return [codes.reference, scope.base + tree.at]
      case 'minus':
        return after(codes.minus, tree.of)
      case 'percent':
        return after(codes.percent, tree.of)
      case 'single':
        return after(codes.single, tree.of)
      case 'array':
        return join([
          [codes.array, tree.rows.length, tree.rows[0]?.length ?? 0],
          ...tree.rows.flat().map((value) => this.#scalar(value)),
        ])
      case 'operation':
        return tree.rest.reduce<Encoded>(
          (left, { by, right }, i) =>
            join([
              [codes.operation, operators.indexOf(by), Number(scope.last && i === tree.rest.length - 1)],
              left,
              this.#encode(right, at, inside),
            ]),
          this.#encode(tree.first, at, inside),
        )
      case 'name':
        return this.#name(tree, at, scope)
      case 'call':
        return this.#call(tree, at, inside)
      case 'apply':
        return this.#applied(this.#encode(tree.what, at, inside), tree.inputs, at, inside)
      case 'spilled':
        return after(codes.spilled, tree.of)
      case 'intersection':
      case 'range':
      case 'spot':
      case 'table':
      case 'union':
        return undefined
    }
  }
  #name(tree: Extract<Tree, { readonly kind: 'name' }>, at: Spot, { words }: Scope): Encoded {
    const slot = tree.sheet === undefined ? words.get(tree.name.toLowerCase()) : undefined
    if (slot !== undefined) return [codes.word, slot]
    this.#mentions.push(tree)
    if (++this.#namesFollowed > mostNames) return undefined
    if (tree.sheet?.book !== undefined || functionNamed(tree.name.toUpperCase()) !== undefined) return undefined
    const found = this.#desk.names.find(tree.name, tree.sheet, at)
    if (found === undefined || found === 'no such sheet' || found.moves) return undefined
    const open = this.#open.get(found)
    if (open !== undefined) return [codes.again, open]
    const named = namedIn(this.#book, { name: tree.name, sheet: tree.sheet }, at.sheetId),
      means = typeof named === 'object' ? treeOf({ ...loadFormula(named.means), kind: 'dynamic' as const }) : undefined,
      base = this.#references.length
    if (means === undefined || asksIn(means).length > 0) return undefined
    for (const range of this.#desk.names.references(found, at)) {
      if (!(range instanceof Range)) return undefined
      this.#references.push([range.sheet, 15, range.fromRow, range.fromColumn, range.toRow, range.toColumn])
    }
    const number = this.#named++
    this.#open.set(found, number)
    const body = this.#encode(means, at, { base, words: new Map(), last: true })
    this.#open.delete(found)
    return join([[codes.named, number], body])
  }
  #call(tree: Extract<Tree, { readonly kind: 'call' }>, at: Spot, scope: Scope): Encoded {
    if (tree.name === 'LET') return this.#let(tree.inputs, at, scope)
    if (tree.name === 'LAMBDA') return this.#lambda(tree.inputs, at, scope)
    if (standsInForGoogle(tree.name) && this.#desk.names.find(tree.name, undefined, at) === undefined)
      return this.#encode({ kind: 'value', value: { error: '#NAME?' } }, at, scope)
    if (functionNamed(tree.name) === undefined)
      return this.#applied(
        this.#name({ kind: 'name', name: tree.name, sheet: undefined }, at, scope),
        tree.inputs,
        at,
        scope,
      )
    if (scope.words.has(tree.name.toLowerCase())) return undefined
    const inputs = tree.inputs.map((input, i) => {
      const given = functionGiven(tree.name, tree.inputs, i)
      return given === undefined || scope.words.has(given.toLowerCase())
        ? this.#encode(input, at, scope)
        : this.#function(given, tree.name, tree.inputs.length, at)
    })
    return totalsAlongside.has(tree.name) && !this.#readsTotals(inputs)
      ? undefined
      : join([this.#called(tree.name, tree.inputs.length), ...inputs])
  }
  #readsTotals([tested, , totalled]: readonly Encoded[]): boolean {
    if (totalled === undefined || totalled[0] === codes.omitted) return true
    const found = totalsRead(this.#referenced(tested), this.#referenced(totalled))
    if (found !== undefined && found !== 'as written') this.#references.push(found)
    return found !== undefined
  }
  #referenced(code: Encoded): readonly number[] | undefined {
    const [kind, number = 0] = code?.[0] === codes.named ? code.slice(2) : (code ?? [])
    return kind === codes.reference ? this.#references[number] : undefined
  }
  #called(name: string, count: number): Encoded {
    const f = functionNamed(name),
      number = this.#words.functionNumber(name),
      lent = f === undefined || !fitsCount(f, count) ? undefined : this.#lent.codeOf(f, count)
    if (number < 0) return join([[codes.lent], lent])
    return [...(lent === undefined ? [] : [codes.twin, ...lent]), codes.call, number, count]
  }
  #applied(what: Encoded, inputs: readonly Tree[], at: Spot, scope: Scope): Encoded {
    return join([[codes.apply], what, [inputs.length], ...inputs.map((input) => this.#encode(input, at, scope))])
  }
  #lambda(inputs: readonly Tree[], at: Spot, scope: Scope): Encoded {
    const words = new Map(scope.words),
      slots: number[] = [],
      body = inputs.at(-1)
    let least = 0
    if (body === undefined) return undefined
    for (const input of inputs.slice(0, -1)) {
      if (input.kind !== 'name') return undefined
      words.set(input.name.toLowerCase(), this.#slots)
      slots.push(this.#slots++)
      if (input.optional !== true) least = slots.length
    }
    return join([[codes.lambda, least, slots.length, ...slots], this.#encode(body, at, { ...scope, words })])
  }
  #function(name: string, called: string, count: number, at: Spot): Encoded {
    const given = called === 'MAP' ? count - 1 : linesGiven.get(called),
      f = functionNamed(name)
    this.#mentions.push({ kind: 'name', name, sheet: undefined })
    if (
      given === undefined ||
      this.#desk.names.find(name, undefined, at) !== undefined ||
      f === undefined ||
      !fitsCount(f, given)
    )
      return undefined
    const slots = Array.from({ length: given }, () => this.#slots++)
    return join([
      [codes.lambda, given, given, ...slots],
      this.#called(name, given),
      slots.flatMap((slot) => [codes.word, slot]),
    ])
  }
  #let(inputs: readonly Tree[], at: Spot, scope: Scope): Encoded {
    const words = new Map(scope.words),
      said: Encoded[] = [],
      body = inputs.at(-1)
    if (inputs.length % 2 === 0 || inputs.length < 3 || body === undefined) return undefined
    for (let i = 0; i + 1 < inputs.length; i += 2) {
      const name = inputs[i],
        means = inputs[i + 1]
      if (name?.kind !== 'name' || means === undefined) return undefined
      const value = this.#encode(means, at, { ...scope, words })
      words.set(name.name.toLowerCase(), this.#slots)
      said.push([this.#slots++], value)
    }
    return join([[codes.let, said.length / 2], ...said, this.#encode(body, at, { ...scope, words })])
  }
}
const fits = ({ kind, area }: Formula): boolean =>
  kind === 'plain' ||
  (kind === 'dynamic' && (area === undefined || (area.fromRow === area.toRow && area.fromColumn === area.toColumn)))
function join(parts: readonly Encoded[]): Encoded {
  const all: number[] = []
  for (const part of parts) {
    if (part === undefined) return undefined
    for (const n of part) all.push(n)
  }
  return all
}
