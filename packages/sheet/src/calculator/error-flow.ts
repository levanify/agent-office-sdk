import { Result } from 'effect'
import { namedIn, standsInForGoogle, versionedFunction } from './named-in.ts'
import type { SheetId } from '../model/ids.ts'
import type { Formula, Scalar } from '../model/cell.ts'
import type { DefinedName, WorkbookReader } from '../model/workbook.ts'
import { loadFormula } from './formula-text.ts'
import { reading } from './formula-tokens.ts'
import { tokensOf, treeFrom, type Tree } from './formula-tree.ts'
import { functionGiven, functionIn, functionsStacked } from './function-inputs.ts'
import { functionNamed } from './function-list.ts'

const deepestNames = 20
export interface AboutCalls {
  readonly unsupported: readonly string[]
  readonly unknownNames: readonly string[]
}
export interface NotKnown {
  readonly kind: 'unknown function' | 'unknown name' | 'circular name' | 'other workbook' | 'only Excel knows'
  readonly name: string
}
export type Called = NotKnown | { readonly kind: 'function'; readonly name: string }
interface Home {
  readonly book: WorkbookReader
  readonly sheet: SheetId
  readonly path: readonly DefinedName[]
  readonly recursiveName?: string | undefined
  readonly take: (called: Called) => void
}
const literalOf = (tree: Tree): Scalar | undefined => (tree.kind === 'value' ? tree.value : undefined)
const said = (value: Scalar | undefined): string =>
  typeof value === 'string' ? `"${value}"` : typeof value === 'number' ? String(value) : '…'

function inName(home: Home, { name, sheet }: Extract<Tree, { readonly kind: 'name' }>, called: boolean): void {
  if (called && sheet === undefined && home.recursiveName === name.toLowerCase()) return
  const found = namedIn(home.book, { name, sheet }, home.sheet)
  if (sheet?.book !== undefined) {
    home.take({ kind: 'other workbook', name: `[${sheet.book}]` })
    return
  }
  if (found === undefined || found === 'no such sheet' || home.path.length > deepestNames) {
    if (called && standsInForGoogle(name)) home.take({ kind: 'function', name })
    else if (called || !tableCalled(home.book, name))
      home.take({ kind: called && !versionedFunction(name) ? 'unknown function' : 'unknown name', name })
  } else if (home.path.includes(found)) home.take({ kind: 'circular name', name })
  else
    callsIn(
      loadFormula(found.means),
      { ...home, sheet: found.sheet ?? home.sheet, path: [...home.path, found] },
      found.name,
    )
}
const tableCalled = (book: WorkbookReader, name: string): boolean =>
  book.sheets.some((s) => s.parts.tables.some((t) => t.name.toLowerCase() === name.toLowerCase()))
function inCall(home: Home, name: string, inputs: readonly Tree[], words: readonly string[]): void {
  const givesFunction = (at: number, known: readonly string[]): boolean => {
    const input = inputs[at],
      given = functionGiven(name, inputs, at),
      stacked = functionsStacked(name, inputs, at)
    if (stacked !== undefined) {
      for (const one of stacked) {
        const f = functionIn(one)
        if (f === undefined) inTree(home, one, known)
        else home.take({ kind: 'function', name: f })
      }
      return true
    }
    if (given === undefined || input?.kind !== 'name' || known.includes(input.name.toLowerCase())) return false
    if (namedIn(home.book, { name: input.name, sheet: undefined }, home.sheet) !== undefined) return false
    home.take({ kind: 'function', name: given })
    return true
  }
  if (name === 'LET' || name === 'LAMBDA') {
    let known = words
    for (const [i, input] of inputs.entries()) {
      if (input.kind === 'name' && i < inputs.length - 1 && (name === 'LAMBDA' || i % 2 === 0))
        known = [...known, input.name.toLowerCase()]
      else if (!givesFunction(i, known)) inTree(home, input, known)
    }
    home.take({ kind: 'function', name })
    return
  }
  const known = functionNamed(name),
    literals = inputs.map(literalOf)
  if (known === undefined) {
    if (!words.includes(name.toLowerCase())) inName(home, { kind: 'name', sheet: undefined, name }, true)
  } else
    home.take(
      known.needsExcel(literals)
        ? { kind: 'only Excel knows', name: `${name}(${literals.map(said).join(',')})` }
        : { kind: 'function', name },
    )
  for (const [i, input] of inputs.entries()) if (!givesFunction(i, words)) inTree(home, input, words)
}
function inTree(home: Home, tree: Tree, words: readonly string[]): void {
  switch (tree.kind) {
    case 'value':
    case 'omitted':
    case 'array':
    case 'reference':
      return
    case 'group':
    case 'spilled':
    case 'single':
    case 'minus':
    case 'plus':
    case 'percent':
      inTree(home, tree.of, words)
      return
    case 'spot':
      if (tree.sheet?.book !== undefined) home.take({ kind: 'other workbook', name: `[${tree.sheet.book}]` })
      return
    case 'name':
      if (tree.sheet !== undefined || !words.includes(tree.name.toLowerCase())) inName(home, tree, false)
      return
    case 'table':
      if (tree.table !== '' && !tableCalled(home.book, tree.table))
        home.take({ kind: 'unknown name', name: tree.table })
      return
    case 'range':
    case 'intersection':
    case 'union':
      for (const one of tree.of) inTree(home, one, words)
      return
    case 'operation':
      inTree(home, tree.first, words)
      for (const { right } of tree.rest) inTree(home, right, words)
      return
    case 'call':
      inCall(home, tree.name, tree.inputs, words)
      return
    case 'apply':
      inTree(home, tree.what, words)
      for (const input of tree.inputs) inTree(home, input, words)
  }
}
function callsIn(formula: Formula, home: Home, defining?: string): void {
  if (formula.kind === 'data_table') return
  const read = reading(() => treeFrom(tokensOf(formula)))
  if (Result.isFailure(read)) {
    home.take({ kind: 'only Excel knows', name: 'this formula' })
    return
  }
  const tree = read.success,
    recursiveName = tree.kind === 'call' && tree.name === 'LAMBDA' ? defining?.toLowerCase() : undefined
  inTree({ ...home, recursiveName }, tree, [])
}
export function calledIn(formula: Formula, book: WorkbookReader, sheet: SheetId, defining?: string): readonly Called[] {
  const found = new Map<string, Called>()
  callsIn(
    formula,
    {
      book,
      sheet,
      path: [],
      take: (called) => {
        found.set(`${called.kind} ${called.name}`, called)
      },
    },
    defining,
  )
  return [...found.values()]
}
export const passesErrorsOn = (formula: Formula, book: WorkbookReader, home: SheetId): boolean =>
  formula.kind !== 'data_table' &&
  calledIn(formula, book, home).every(
    ({ kind, name }) =>
      kind === 'unknown name' ||
      ((kind === 'function' || kind === 'only Excel knows') &&
        (name === 'LET' || name === 'LAMBDA' || functionNamed(name)?.errors === 'passed')),
  )
export function notCalculated(formula: Formula, book: WorkbookReader, home: SheetId): AboutCalls {
  const called = calledIn(formula, book, home)
  return {
    unsupported: called.filter((c) => c.kind !== 'function' && c.kind !== 'unknown name').map((c) => c.name),
    unknownNames: called.filter((c) => c.kind === 'unknown name').map((c) => c.name),
  }
}
