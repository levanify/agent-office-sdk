import { addAll } from '../model/extremes.ts'
import type { ErrorValue, Scalar } from '../model/cell.ts'
import { ScaledSum } from './totals.ts'
import { sortedPlaces } from './sorting.ts'
import { Block, failures, isFailure } from './value.ts'

type Operation = 'SUM' | 'AVG' | 'MIN' | 'MAX' | 'COUNT'
interface Field {
  readonly column: number
  readonly operation?: Operation
}
interface Query {
  readonly fields: readonly Field[]
  readonly tests: readonly ((row: number) => boolean)[]
  readonly groups: readonly number[]
  readonly order: readonly { readonly index: number; readonly direction: number }[]
  readonly limit: number
}
const fieldName = (token: string): number => {
  if (/^COL[1-9][0-9]*$/.test(token)) return Number(token.slice(3)) - 1
  if (!/^[A-Z]{1,3}$/.test(token)) return -1
  return Array.from(token).reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1
}
function predicate(op: string, token: string): ((cell: Scalar) => boolean) | undefined {
  const value = token.startsWith("'")
    ? token.slice(1, -1).replaceAll("''", "'")
    : token === 'TRUE' || token === 'FALSE'
      ? token === 'TRUE'
      : Number(token)
  if (token === '' || (typeof value === 'number' && !Number.isFinite(value))) return undefined
  if (!['=', '!=', '<>', '>', '<', '>=', '<='].includes(op)) return undefined
  return (cell) => {
    if (cell === null || isFailure(cell) || typeof cell !== typeof value) return false
    switch (op) {
      case '=':
        return cell === value
      case '>':
        return cell > value
      case '>=':
        return cell >= value
      case '<':
        return cell < value
      case '<=':
        return cell <= value
      default:
        return cell !== value
    }
  }
}
function parse(source: Block, text: string): Query | ErrorValue {
  if (text.length > 4096) return failures.value
  const tokens: readonly string[] =
    text.match(
      /'(?:''|[^'])*'|[a-zA-Z][a-zA-Z0-9]*|[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?|<>|!=|<=|>=|\S/g,
    ) ?? []
  if (tokens.length > 512 || tokens.includes("'")) return failures.value
  let cursor = 0
  const read = (): string => {
    const token = tokens[cursor++] ?? ''
    return token.startsWith("'") ? token : token.toUpperCase()
  }
  const take = (word: string): boolean => {
    if (tokens[cursor]?.toUpperCase() !== word) return false
    cursor++
    return true
  }
  const field = (): Field | ErrorValue => {
    const token = read()
    if (token === 'SUM' || token === 'AVG' || token === 'MIN' || token === 'MAX' || token === 'COUNT') {
      if (!take('(')) return failures.value
      const column = fieldName(read())
      if (!take(')')) return failures.value
      return column < 0 || column >= source.columns ? failures.reference : { operation: token, column }
    }
    const column = fieldName(token)
    return column < 0 || column >= source.columns ? failures.reference : { column }
  }
  if (!take('SELECT')) return failures.value
  const fields: Field[] = [],
    tests: ((row: number) => boolean)[] = [],
    groups: number[] = [],
    order: { readonly index: number; readonly direction: number }[] = []
  if (take('*')) {
    for (let column = 0; column < source.columns; column++) fields.push({ column })
  } else {
    do {
      const selected = field()
      if ('error' in selected) return selected
      fields.push(selected)
    } while (take(','))
  }
  if (take('WHERE')) {
    do {
      const column = fieldName(read())
      if (column < 0 || column >= source.columns) return failures.reference
      if (take('IS')) {
        const not = take('NOT')
        if (!take('NULL')) return failures.value
        tests.push((row) => (source.at(row, column) === null) !== not)
      } else {
        const matches = predicate(read(), read())
        if (matches === undefined) return failures.value
        tests.push((row) => matches(source.at(row, column)))
      }
    } while (take('AND'))
  }
  if (take('GROUP')) {
    if (!take('BY')) return failures.value
    do {
      const column = fieldName(read())
      if (column < 0 || column >= source.columns) return failures.reference
      groups.push(column)
    } while (take(','))
  }
  if (groups.length > 0 || fields.some((f) => f.operation !== undefined)) {
    if (fields.some((f) => f.operation === undefined && !groups.includes(f.column))) return failures.value
  }
  if (take('ORDER')) {
    if (!take('BY')) return failures.value
    do {
      const sorted = field()
      if ('error' in sorted) return sorted
      const index = fields.findIndex((f) => f.column === sorted.column && f.operation === sorted.operation)
      if (index < 0) return failures.value
      const descending = take('DESC')
      if (!descending) take('ASC')
      order.push({ index, direction: descending ? -1 : 1 })
    } while (take(','))
  }
  const limit = take('LIMIT') ? Number(read()) : source.rows
  if (cursor !== tokens.length || !Number.isSafeInteger(limit) || limit < 1) return failures.value
  return { fields, tests, groups, order, limit }
}
function aggregate(source: Block, rows: readonly number[], { column, operation }: Field): Scalar {
  if (operation === undefined) return source.at(rows[0] ?? 0, column)
  const sum = operation === 'AVG' || operation === 'SUM' ? new ScaledSum() : undefined
  let count = 0,
    extreme = 0
  for (const row of rows) {
    const n = source.at(row, column)
    if (isFailure(n)) return n
    if (operation === 'COUNT') {
      if (n !== null) count++
      continue
    }
    if (typeof n !== 'number') continue
    if (operation === 'MIN') extreme = count === 0 ? n : Math.min(extreme, n)
    else if (operation === 'MAX') extreme = count === 0 ? n : Math.max(extreme, n)
    else sum?.add(n)
    count++
  }
  if (operation === 'COUNT') return count
  if (count === 0) return null
  const result = sum?.result(operation === 'AVG' ? count : 1) ?? extreme
  return Number.isFinite(result) ? result : failures.number
}
export function tableQuery(source: Block, expression: string, headers: number): Block | ErrorValue {
  if (headers !== 0 && headers !== 1) return failures.value
  const plan = parse(source, expression)
  if ('error' in plan) return plan
  const { fields, tests, groups, order, limit } = plan
  if (source.rows * (fields.length + tests.length + groups.length + order.length) > 4_000_000) return failures.number
  const grouped = groups.length > 0 || fields.some((f) => f.operation !== undefined)
  const buckets = new Map<string, number[]>(),
    selected: Scalar[][] = []
  for (let row = headers; row < source.rows; row++) {
    if (tests.some((matches) => !matches(row))) continue
    if (grouped) {
      const key = JSON.stringify(groups.map((column) => source.at(row, column)))
      const bucket = buckets.get(key)
      if (bucket === undefined) buckets.set(key, [row])
      else bucket.push(row)
    } else {
      selected.push(fields.map(({ column }) => source.at(row, column)))
      if (order.length === 0 && selected.length === limit) break
    }
  }
  for (const rows of buckets.values()) selected.push(fields.map((field) => aggregate(source, rows, field)))
  if (selected.length === 0) return failures.missing
  const values: Scalar[] = []
  if (headers === 1)
    for (const { column, operation } of fields) {
      const label = source.at(0, column)
      values.push(
        operation === undefined || isFailure(label)
          ? label
          : (operation.toLowerCase() + ' ' + String(label ?? '')).trim(),
      )
    }
  const indices =
    order.length === 0
      ? undefined
      : sortedPlaces(
          selected.length,
          order.map(({ index, direction }) => ({ order: direction, at: (i) => selected[i]?.[index] ?? null })),
        )
  const length = Math.min(selected.length, limit)
  for (let i = 0; i < length; i++) addAll(values, selected[indices?.[i] ?? i] ?? [])
  return new Block(length + headers, fields.length, values)
}
