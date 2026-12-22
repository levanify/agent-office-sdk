import { isRefusal } from '@office/core'
import { readFormula, type Where } from '../calculator/formula-text.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { Formula } from '../model/cell.ts'
import { badXls } from './xls-container.ts'
import { xlsErrors, xlsFunctions, xlsOperators } from './xls-formulas.data.ts'
import { Biff } from './xls-records.ts'

interface Tables {
  readonly version?: 12
  readonly shared: boolean
  readonly sheets: readonly (string | undefined)[]
  readonly names: readonly (string | undefined)[]
  readonly lost: (reason: string) => undefined
}
export function xlsFormula(bytes: Uint8Array, where: Where, tables: Tables): Formula | undefined {
  const data = new Biff(bytes),
    stack: string[] = []
  const pop = () => stack.pop() ?? badXls('Incomplete expression.')
  let at = 0
  let areas: 'value' | 'other' | undefined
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
  function address(row: number, column: number): string {
    if (row > maxRow || (column & 0x3fff) > maxColumn) badXls('Invalid formula reference.')
    return (
      ((column & 0x4000) !== 0 ? '' : '$') +
      columnLetters((column & maxColumn) + 1) +
      ((column & 0x8000) !== 0 ? '' : '$') +
      (row + 1)
    )
  }
  function apply(name: string, count: number) {
    if (count > stack.length) badXls('Missing function arguments.')
    stack.push(name + '(' + stack.splice(stack.length - count).join(',') + ')')
  }
  if (bytes.length > 2048) return tables.lost('oversized formula')
  while (at < bytes.length) {
    const raw = byte(),
      token = raw >= 32 ? 32 + (raw & 31) : raw
    if ((token === 37 || token === 45 || token === 59) && areas !== 'other')
      areas = (raw & 0x60) === 0x40 ? 'value' : 'other'
    const unsupported = () => tables.lost('token 0x' + raw.toString(16).padStart(2, '0'))
    if (token >= 3 && token <= 14) {
      const right = pop(),
        left = pop()
      stack.push('(' + left + xlsOperators[token - 3] + right + ')')
    } else if (token === 18 || token === 19) stack.push((token === 18 ? '+' : '-') + '(' + pop() + ')')
    else if (token === 20) stack.push('(' + pop() + ')%')
    else if (token === 21) stack.push('(' + pop() + ')')
    else if (token === 22) stack.push('')
    else if (token === 23) {
      const count = binary ? word() : byte(),
        wide = binary || (byte() & 1) === 1
      const text = data.text(at, count, wide)
      at += count * (wide ? 2 : 1)
      if (!text.isWellFormed()) badXls('Invalid literal in formula.')
      stack.push('"' + text.replaceAll('"', '""') + '"')
    } else if (token === 25) {
      const flags = byte()
      word()
      if (flags === 16) apply('SUM', 1)
      else if (![0, 1, 2, 8, 32, 64, 65].includes(flags)) return unsupported()
    } else if (token === 28) stack.push(xlsErrors.get(byte()) ?? badXls('Invalid formula error.'))
    else if (token === 29) stack.push(byte() === 0 ? 'FALSE' : 'TRUE')
    else if (token === 30) stack.push(String(word()))
    else if (token === 31) {
      stack.push(String(data.number(at)))
      at += 8
    } else if (token === 33 || token === 34) {
      const count = token === 34 ? byte() : undefined,
        id = word(),
        fn = xlsFunctions.get(id)
      if (fn === undefined) return tables.lost('function ' + id)
      const arity = count ?? fn[1]
      if (arity === undefined || arity > 30 || (fn[1] !== undefined && arity !== fn[1])) return unsupported()
      apply(fn[0], arity)
    } else if (token === 35) {
      const name = tables.names[data.long(at) - 1]
      at += 4
      if (name === undefined) return unsupported()
      stack.push(name)
    } else if (tables.shared && (token === 44 || token === 45)) {
      const relative = (r: number, c: number) => {
        const row = (c & 0x8000) !== 0 ? ((where.row ?? 1) - 1 + r) & maxRow : r
        const column = (c & 0x4000) !== 0 ? (((where.column ?? 1) - 1 + c) & maxColumn) | (c & 0xc000) : c
        return address(row, column)
      }
      const first = rowIndex()
      if (token === 44) stack.push(relative(first, word()))
      else {
        const last = rowIndex()
        stack.push(relative(first, word()) + ':' + relative(last, word()))
      }
    } else if (token === 36 || token === 37 || token === 58 || token === 59) {
      const sheet = token >= 58 ? tables.sheets[word()] : ''
      if (sheet === undefined) return unsupported()
      const start = sheet === '' ? '' : quotedSheet(sheet) + '!'
      if (token === 36 || token === 58) stack.push(start + address(rowIndex(), word()))
      else {
        const row = rowIndex(),
          last = rowIndex()
        stack.push(start + address(row, word()) + ':' + address(last, word()))
      }
    } else return unsupported()
    if ((stack.at(-1)?.length ?? 0) > 8192 || stack.length > 256) return tables.lost('large formula')
  }
  if (stack.length !== 1) badXls('Invalid formula stack.')
  const expression = pop()
  let depth = 0
  for (const char of expression) {
    if (char === '(' && ++depth > 96) return tables.lost('deep formula')
    if (char === ')') depth--
  }
  const result = readFormula(expression, where)
  if (!isRefusal(result)) {
    if (result.kind === 'plain') return result
    if (result.kind === 'dynamic' && areas === 'value') return { ...result, kind: 'plain' }
  }
  return tables.lost('formula expression')
}
