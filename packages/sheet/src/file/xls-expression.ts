import { plainName } from '../calculator/formula-tokens.ts'
import { isRefusal } from '@office/core'
import { readFormula, type Where } from '../calculator/formula-text.ts'
import { writeSheetWords } from '../calculator/formula-reference.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { Formula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { Lost } from './lost-formulas.ts'
import { BiffTail } from './xls-arrays.ts'
import { badXls } from './xls-container.ts'
import { xlsErrors, xlsFunctions, xlsOperators } from './xls-formulas.data.ts'
import { newerThanXls, xlsFunctionsRead } from './xls-functions-read.data.ts'
import { Biff } from './xls-records.ts'

export type SheetsMeant = { readonly first: string; readonly last?: string | undefined } | 'gone' | 'outside'
export interface NameMeant {
  readonly text: string
  readonly sheet?: { readonly id: SheetId; readonly name: string } | undefined
  readonly is?: 'function' | 'macro' | 'unclear'
  readonly why?: string
}
export interface Tables {
  readonly version?: 12
  readonly shared: boolean
  readonly isName?: boolean
  readonly sheets: readonly (SheetsMeant | undefined)[]
  readonly names: readonly (NameMeant | undefined)[]
  readonly outerNames?: (link: number, index: number) => NameMeant | 'outside' | undefined
  readonly tail?: Uint8Array | undefined
  readonly lost: Lost
}
interface Term {
  readonly text: string
  readonly rank: number
  readonly name?: NameMeant
}
const signed = 6,
  percent = 7,
  united = 8,
  crossed = 9,
  spanned = 10,
  whole = 11,
  userFunction = 255
const ranks = [3, 3, 4, 4, 5, 2, 1, 1, 1, 1, 1, 1] as const,
  joins: ReadonlyMap<number, readonly [mark: string, rank: number]> = new Map([
    [15, [' ', crossed]],
    [16, [',', united]],
    [17, [':', spanned]],
  ]),
  jumps: ReadonlySet<number> = new Set([0, 1, 2, 8, 32, 64, 65])
const atLeast = (rank: number, term: Term, isInput = false): string =>
  term.rank < rank && (!isInput || term.rank === united) ? `(${term.text})` : term.text
export const outside = 'a link to another workbook'
function functionName(name: string): string {
  const bare = name.toUpperCase().replace(/^_XLFN\./, '')
  return newerThanXls.has(bare) ? bare : plainName(name)
}
export function xlsFormula(bytes: Uint8Array, where: Where, tables: Tables): Formula | undefined {
  const data = new Biff(bytes),
    stack: Term[] = []
  let unclear: NameMeant | undefined
  const pop = () => {
    const term = stack.pop() ?? badXls('Incomplete expression.')
    if (term.name?.is !== undefined) unclear = term.name
    return term
  }
  const push = (text: string, rank = whole) => stack.push({ text, rank })
  const lost = (reason: string) => tables.lost(reason, where),
    tail = new BiffTail(tables.tail ?? new Uint8Array())
  let at = 0
  function byte() {
    return data.byte(at++)
  }
  function word() {
    const n = data.word(at)
    at += 2
    return n
  }
  const binary = tables.version === 12
  const maxRow = binary ? 1048575 : 65535,
    maxColumn = binary ? 16383 : 255
  function rowIndex() {
    if (!binary) return word()
    const n = data.long(at)
    at += 4
    return n
  }
  const rowText = (row: number, column: number) => ((column & 0x8000) !== 0 ? '' : '$') + (row + 1),
    columnText = (column: number) => ((column & 0x4000) !== 0 ? '' : '$') + columnLetters((column & maxColumn) + 1)
  function moved(r: number, c: number, isRelative: boolean): readonly [number, number] {
    const row = isRelative && (c & 0x8000) !== 0 ? ((where.row ?? 1) - 1 + r) & maxRow : r,
      column = isRelative && (c & 0x4000) !== 0 ? (((where.column ?? 1) - 1 + c) & maxColumn) | (c & 0xc000) : c
    if (row > maxRow || (column & 0x3fff) > maxColumn) badXls('Invalid formula reference.')
    return [row, column]
  }
  function reference(isArea: boolean, isRelative: boolean): string {
    const first = rowIndex(),
      last = isArea ? rowIndex() : first,
      [top, left] = moved(first, word(), isRelative)
    if (!isArea) return columnText(left) + rowText(top, left)
    const [bottom, right] = moved(last, word(), isRelative)
    return top === 0 && bottom === maxRow
      ? columnText(left) + ':' + columnText(right)
      : (left & maxColumn) === 0 && (right & maxColumn) === maxColumn
        ? rowText(top, left) + ':' + rowText(bottom, right)
        : columnText(left) + rowText(top, left) + ':' + columnText(right) + rowText(bottom, right)
  }
  function apply(name: string, count: number) {
    if (count > stack.length) badXls('Missing function arguments.')
    const given = stack.splice(stack.length - count).map((term) => {
      if (term.name?.is !== undefined) unclear = term.name
      return atLeast(united + 1, term, true)
    })
    push(name + '(' + given.join(',') + ')')
  }
  function named(name: NameMeant) {
    const own = name.sheet === undefined || name.sheet.id === where.sheet.id
    stack.push({ text: (own ? '' : quotedSheet(name.sheet.name) + '!') + name.text, rank: whole, name })
  }
  if (bytes.length > 2048) return lost('a very long formula')
  while (at < bytes.length) {
    const raw = byte(),
      token = raw >= 32 ? 32 + (raw & 31) : raw
    const unsupported = () => lost('a part that we cannot read (0x' + raw.toString(16).padStart(2, '0') + ')'),
      join = joins.get(token)
    if (token >= 3 && token <= 14) {
      const right = pop(),
        left = pop()
      const rank = ranks[token - 3] ?? whole
      push(atLeast(rank, left) + xlsOperators[token - 3] + atLeast(rank + 1, right), rank)
    } else if (join !== undefined) {
      const right = pop(),
        left = pop(),
        [mark, rank] = join
      push(atLeast(rank, left) + mark + atLeast(rank + 1, right), rank)
    } else if (token === 18 || token === 19) push((token === 18 ? '+' : '-') + atLeast(signed, pop()), signed)
    else if (token === 20) push(atLeast(percent, pop()) + '%', percent)
    else if (token === 21) push('(' + pop().text + ')')
    else if (token === 22) push('')
    else if (token === 23) {
      const count = binary ? word() : byte(),
        wide = binary || (byte() & 1) === 1
      const text = data.text(at, count, wide)
      at += count * (wide ? 2 : 1)
      if (!text.isWellFormed()) badXls('Invalid literal in formula.')
      push('"' + text.replaceAll('"', '""') + '"')
    } else if (token === 25) {
      const flags = byte(),
        size = word()
      if (flags === 16) apply('SUM', 1)
      else if (flags === 4) at += 2 * (size + 1)
      else if (!jumps.has(flags)) return unsupported()
    } else if (token === 28) push(xlsErrors.get(byte()) ?? badXls('Invalid formula error.'))
    else if (token === 29) push(byte() === 0 ? 'FALSE' : 'TRUE')
    else if (token === 30) push(String(word()))
    else if (token === 31) {
      const value = data.number(at)
      push(String(value), value < 0 || Object.is(value, -0) ? signed : whole)
      at += 8
    } else if (token === 32) {
      at += binary ? 14 : 7
      const block = binary ? undefined : tail.array()
      if (block === undefined) return unsupported()
      push(block)
    } else if (token === 33 || token === 34) {
      const count = token === 34 ? byte() & 127 : undefined,
        id = word(),
        fn = xlsFunctions.get(id) ?? xlsFunctionsRead.get(id)
      if (id === userFunction && count !== undefined && count > 0) {
        const called = stack.splice(Math.max(0, stack.length - count), 1)[0]?.name
        if (called !== undefined && called.is !== 'function')
          return lost('a function from the macros of the file, which are not taken over')
        if (called === undefined) return unsupported()
        apply(functionName(called.text), count - 1)
        continue
      }
      if (fn === undefined) return lost('a function that only macro sheets use (' + id + ')')
      const arity = count ?? fn[1]
      if (arity === undefined || arity > 30 || (fn[1] !== undefined && arity !== fn[1])) return unsupported()
      apply(fn[0], arity)
    } else if (token === 35) {
      const name = tables.names[data.long(at) - 1]
      at += 4
      if (name === undefined) return lost('a name that the file does not explain')
      named(name)
    } else if (token === 57) {
      const link = word(),
        name = tables.outerNames?.(link, data.long(at))
      at += 4
      if (name === 'outside') return lost(outside)
      if (name === undefined) return unsupported()
      named(name)
    } else if (token >= 38 && token <= 40) {
      at += 6
      if (token === 38 && !binary) tail.skipAreas()
    } else if (token === 41) at += 2
    else if (token === 42 || token === 43 || token === 60 || token === 61) {
      const corners = token === 42 || token === 60 ? 1 : 2
      at += (token >= 60 ? 2 : 0) + corners * (binary ? 6 : 4)
      push('#REF!')
    } else if (tables.shared && (token === 44 || token === 45)) push(reference(token === 45, true))
    else if (token === 36 || token === 37) push(reference(token === 37, false))
    else if (token === 58 || token === 59) {
      const sheet = tables.sheets[word()]
      if (sheet === 'outside') return lost(outside)
      if (sheet === undefined) return unsupported()
      const at = reference(token === 59, tables.isName === true)
      push(sheet === 'gone' ? '#REF!' : writeSheetWords({ book: undefined, last: undefined, ...sheet }) + at)
    } else return unsupported()
    if ((stack.at(-1)?.text.length ?? 0) > 8192 || stack.length > 256) return lost('a very long formula')
  }
  if (stack.length !== 1) badXls('Invalid formula stack.')
  const expression = pop().text
  if (unclear !== undefined) return lost(unclear.why ?? 'a name that the file does not explain')
  let depth = 0
  for (const char of expression) {
    if (char === '(' && ++depth > 96) return lost('a very deep formula')
    if (char === ')') depth--
  }
  const result = readFormula(expression, where)
  return isRefusal(result) ? lost('something that Excel no longer accepts') : { ...result, kind: 'plain' }
}
