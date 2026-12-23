import { boxOfReference } from '../calculator/formula-reference.ts'
import { givesBlock } from '../calculator/formula-shape.ts'
import { writeFormula, type Where } from '../calculator/formula-text.ts'
import { Unreadable } from '../calculator/formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from '../calculator/formula-tree.ts'
import type { ErrorCode, Formula, Reference, Scalar } from '../model/cell.ts'
import type { SheetReader } from '../model/workbook.ts'
import { whyBadName } from '../model/defined-name.ts'
import { joinXls, long, numberBytes, unicode, words } from './xls-binary.ts'
import {
  givesReference,
  inputOf,
  isDirect,
  onlyReferences,
  sumsLists,
  takesLists,
  type Input,
  type Operand,
} from './xls-inputs.ts'
import { xlsErrors, xlsFunctions, xlsOperators } from './xls-formulas.data.ts'

const functions: ReadonlyMap<string, readonly [number, number | undefined]> = new Map(
  [...xlsFunctions].map(([id, [name, arity]]) => [name, [id, arity]]),
)
const errors: ReadonlyMap<ErrorCode, number> = new Map([...xlsErrors].map(([id, name]) => [name, id]))
export const errorByte = (error: ErrorCode) => errors.get(error)
const token = (...values: readonly number[]) => Uint8Array.of(...values)
function literal(value: Scalar, binary: boolean) {
  if (value === null) return undefined
  if (typeof value === 'boolean') return token(29, Number(value))
  if (typeof value === 'string')
    return value.length > 255
      ? undefined
      : joinXls([binary ? token(23, value.length, 0) : token(23, value.length, 1), unicode(value)])
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return undefined
    return Number.isInteger(value) && value >= 0 && value <= 65535
      ? joinXls([token(30), words(value)])
      : joinXls([token(31), numberBytes(value)])
  }
  const error = errorByte(value.error)
  return error === undefined ? undefined : token(28, error)
}
const operandClass = { reference: 0x20, value: 0x40, array: 0x60 } as const
export function xlsPoint(
  reference: Reference,
  own: SheetReader,
  sheets: readonly SheetReader[],
  operand: Operand,
  binary = false,
) {
  if (reference.lastSheet !== undefined || reference.shape === 'columns' || reference.shape === 'rows') return undefined
  const target = reference.sheet === undefined ? own : sheets.find((s) => s.id === reference.sheet)
  if (target === undefined) return undefined
  const index = sheets.indexOf(target),
    box = boxOfReference(target, reference)
  if (box === undefined || (!binary && (box.toColumn > 256 || box.toRow > 65536))) return undefined
  const code = operandClass[operand] + (reference.sheet === undefined ? 4 : 26) + (reference.shape === 'cell' ? 0 : 1)
  const prefix = reference.sheet === undefined ? token(code) : joinXls([token(code), words(index)])
  const column = (position: number, c: boolean, r: boolean) => position - 1 + (c ? 0 : 16384) + (r ? 0 : 32768)
  const fixed = reference.fixed,
    from = column(box.fromColumn, fixed.fromColumn, fixed.fromRow)
  const row = binary ? long : words
  const first = row(box.fromRow - 1)
  if (reference.shape === 'cell') return joinXls([prefix, first, words(from)])
  return joinXls([prefix, first, row(box.toRow - 1), words(from, column(box.toColumn, fixed.toColumn, fixed.toRow))])
}
interface Place {
  readonly as: Operand
  readonly lists: boolean
}
const cell = { as: 'value', lists: false } as const,
  list = { as: 'array', lists: true } as const
export function formulaBytes(
  formula: Formula,
  where: Where,
  sheets: readonly SheetReader[],
  field: (name: string) => number | undefined,
  version: 8 | 12 = 8,
): Uint8Array | undefined {
  if (formula.kind !== 'plain' || writeFormula(formula, where).length > 1024) return undefined
  let tree: Tree
  try {
    tree = treeFrom(tokensOf(formula))
  } catch (error) {
    if (error instanceof Unreadable) return undefined
    throw error
  }
  const references = formula.parts.filter((p) => typeof p !== 'string')
  const isMany = (t: Tree) => givesBlock(t, where.book, where.sheet, references)
  function placeOf(name: string, input: Tree, kind: Input, outer: Place): Place | undefined {
    const inner = outer.lists ? list : cell,
      direct = isDirect(input),
      range: Place = { as: 'reference', lists: outer.lists }
    switch (kind) {
      case 'value':
        return outer.lists && !takesLists.has(name) && isMany(input) ? undefined : inner
      case 'single':
        return outer.as !== 'value' && isMany(input) ? undefined : cell
      case 'array':
        return name === 'MODE' && !direct && isMany(input) ? undefined : list
      case 'listed':
        return direct ? range : givesReference(input) ? undefined : list
      case 'answer':
        if (direct) return range
        if (givesReference(input)) return outer.lists || input.kind === 'plus' ? undefined : range
        return isMany(input) && (outer.lists || outer.as !== 'value') ? undefined : cell
      case 'reference':
        if (direct) return range
        if (givesReference(input)) return outer.lists || input.kind === 'plus' ? undefined : range
        if (onlyReferences.has(name)) return undefined
        return isMany(input) && !(outer.lists && sumsLists.has(name)) ? undefined : inner
    }
  }
  function emit(t: Tree, depth: number, place: Place): Uint8Array | undefined {
    if (t.kind === 'omitted') return token(22)
    if (t.kind === 'value') return literal(t.value, version === 12)
    if (t.kind === 'name' && t.sheet === undefined && whyBadName(t.name) === undefined) {
      const index = field(t.name)
      return index === undefined ? undefined : joinXls([token(operandClass[place.as] + 3), long(index)])
    }
    if (t.kind === 'reference') {
      const reference = references[t.at]
      return reference === undefined ? undefined : xlsPoint(reference, where.sheet, sheets, place.as, version === 12)
    }
    if (t.kind === 'operation') {
      const inner = place.lists ? list : cell,
        first = emit(t.first, depth, inner)
      if (first === undefined) return undefined
      const parts = [first]
      for (const operand of t.rest) {
        const right = emit(operand.right, depth, inner)
        if (right === undefined) return undefined
        parts.push(right, token(3 + xlsOperators.indexOf(operand.by)))
      }
      return joinXls(parts)
    }
    if (t.kind === 'group' || t.kind === 'plus' || t.kind === 'minus' || t.kind === 'percent') {
      const argument = emit(t.of, depth, t.kind === 'group' ? place : place.lists ? list : cell)
      return argument === undefined
        ? undefined
        : joinXls([argument, token({ plus: 18, minus: 19, percent: 20, group: 21 }[t.kind])])
    }
    if (t.kind !== 'call' || depth >= 7 || t.inputs.length > 30) return undefined
    const name = t.name.toUpperCase(),
      fn = functions.get(name)
    if (fn === undefined || (fn[1] !== undefined && t.inputs.length !== fn[1])) return undefined
    const parts: Uint8Array[] = []
    for (const [index, input] of t.inputs.entries()) {
      const inner = placeOf(name, input, inputOf(name, index), place),
        bytes = inner === undefined ? undefined : emit(input, depth + 1, inner)
      if (bytes === undefined) return undefined
      parts.push(bytes)
    }
    const code = operandClass[place.as],
      call = joinXls([fn[1] === undefined ? token(code + 2, t.inputs.length) : token(code + 1), words(fn[0])])
    if (name === 'IF') {
      const [test, yes, no] = parts
      if (test === undefined || yes === undefined || parts.length > 3) return undefined
      const last = words(0x819, 3)
      return joinXls([
        test,
        words(0x219, yes.length + 4),
        yes,
        ...(no === undefined ? [] : [words(0x819, no.length + 7), no]),
        last,
        call,
      ])
    }
    return joinXls([...parts, call])
  }
  const result = emit(tree, 0, cell)
  return result !== undefined && result.length <= 1800 ? result : undefined
}
