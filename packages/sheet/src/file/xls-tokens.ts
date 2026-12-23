import { takeAt, takesOne } from '../calculator/call.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { givesBlock } from '../calculator/formula-shape.ts'
import { writeFormula, type Where } from '../calculator/formula-text.ts'
import { Unreadable } from '../calculator/formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from '../calculator/formula-tree.ts'
import { functionNamed } from '../calculator/function-list.ts'
import type { ErrorCode, Formula, Reference, Scalar } from '../model/cell.ts'
import type { SheetReader } from '../model/workbook.ts'
import { whyBadName } from '../model/defined-name.ts'
import { joinXls, long, numberBytes, unicode, words } from './xls-binary.ts'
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
type Operand = keyof typeof operandClass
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
function referenceInput(name: string, index: number): boolean {
  if (
    [
      'COUNT',
      'SUM',
      'AVERAGE',
      'MIN',
      'MAX',
      'STDEV',
      'VAR',
      'AND',
      'OR',
      'COUNTA',
      'PRODUCT',
      'STDEVP',
      'VARP',
      'MEDIAN',
      'AVEDEV',
      'SUMSQ',
      'MODE',
      'ROW',
      'COLUMN',
      'ROWS',
      'COLUMNS',
      'COUNTBLANK',
      'ISREF',
      'AVERAGEA',
      'MAXA',
      'MINA',
      'DEVSQ',
    ].includes(name)
  )
    return true
  if (
    [
      'DGET',
      'DCOUNT',
      'DSUM',
      'DAVERAGE',
      'DMIN',
      'DMAX',
      'DSTDEV',
      'DVAR',
      'DPRODUCT',
      'DSTDEVP',
      'DVARP',
      'DCOUNTA',
      'SUMIF',
    ].includes(name)
  )
    return index !== 1
  if (['VLOOKUP', 'HLOOKUP', 'MATCH', 'RANK'].includes(name)) return index === 1
  return index === 0 && ['COUNTIF', 'INDEX', 'IRR', 'MIRR', 'PERCENTILE'].includes(name)
}
function inputClass(name: string, index: number): Operand {
  if (['SUMXMY2', 'SUMX2MY2', 'SUMX2PY2', 'INTERCEPT', 'SLOPE'].includes(name)) return 'array'
  return referenceInput(name, index) ? 'reference' : 'value'
}
const isDirect = (t: Tree): boolean =>
  t.kind === 'reference' || t.kind === 'name' || (t.kind === 'group' && isDirect(t.of))
function givesReference(t: Tree): boolean {
  if (t.kind === 'group' || t.kind === 'plus') return givesReference(t.of)
  if (t.kind !== 'call') return isDirect(t)
  const f = functionNamed(t.name)
  return (
    f?.gives === 'range' &&
    (!f.takes.some(isLater) || t.inputs.some((input, i) => isLater(takeAt(f, i)) && givesReference(input)))
  )
}
const isLater = (take: string): boolean => take.startsWith('later')
function takesWhole(name: string, index: number): boolean {
  const f = functionNamed(name)
  return f === undefined || !(takesOne(f, index) || isLater(takeAt(f, index)))
}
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
  const keepsWhole = (input: Tree, operand: Operand): boolean =>
    isDirect(input)
      ? operand !== 'value'
      : !givesReference(input) && !givesBlock(input, where.book, where.sheet, references)
  function emit(t: Tree, depth: number, operand: Operand = 'value'): Uint8Array | undefined {
    if (t.kind === 'omitted') return token(22)
    if (t.kind === 'value') return literal(t.value, version === 12)
    if (t.kind === 'name' && t.sheet === undefined && whyBadName(t.name) === undefined) {
      const index = field(t.name)
      return index === undefined ? undefined : joinXls([token(operandClass[operand] + 3), long(index)])
    }
    if (t.kind === 'reference') {
      const reference = references[t.at]
      return reference === undefined ? undefined : xlsPoint(reference, where.sheet, sheets, operand, version === 12)
    }
    if (t.kind === 'operation') {
      const first = emit(t.first, depth)
      if (first === undefined) return undefined
      const parts = [first]
      for (const operand of t.rest) {
        const right = emit(operand.right, depth)
        if (right === undefined) return undefined
        parts.push(right, token(3 + xlsOperators.indexOf(operand.by)))
      }
      return joinXls(parts)
    }
    if (t.kind === 'group' || t.kind === 'plus' || t.kind === 'minus' || t.kind === 'percent') {
      const argument = emit(t.of, depth, operand)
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
      const operand = inputClass(name, index)
      if (takesWhole(name, index) && !keepsWhole(input, operand)) return undefined
      const bytes = emit(input, depth + 1, operand)
      if (bytes === undefined) return undefined
      parts.push(bytes)
    }
    const call = joinXls([fn[1] === undefined ? token(0x42, t.inputs.length) : token(0x41), words(fn[0])])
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
  const result = emit(tree, 0)
  return result !== undefined && result.length <= 1800 ? result : undefined
}
