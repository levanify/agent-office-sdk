import type { NewData, NewSeries } from './new-data.ts'
import { formatNumber, isDateFormat, readFormat } from '../locale/number-format.ts'
import { formatsOf } from './formats-of-values.ts'
import { errorTexts } from './chart-rules.data.ts'
import type { Data, Name, RowLabels, Value } from './chart-spec.ts'
import type { CellBlock } from './has-charts.ts'

export type SeriesIn = 'columns' | 'rows'
const isText = (v: Value): boolean => typeof v === 'string' && v.trim() !== '' && !errorTexts.has(v), isBlank = (v: Value): boolean => v === null || v === ''
const yearly = (v: Value): boolean => typeof v === 'number' && Number.isInteger(v) && v >= 1900 && v <= 2100
export const onlyNumbers = (values: readonly Value[]): readonly Value[] => values.map((v) => (typeof v === 'number' || (typeof v === 'string' && errorTexts.has(v)) ? v : null))

export function flipped(block: CellBlock): CellBlock {
  const height = block.values.length, width = block.values[0]?.length ?? 0
  const turn = <T>(table: readonly (readonly T[])[], none: T): readonly (readonly T[])[] => Array.from({ length: width }, (_, c) => Array.from({ length: height }, (_, r) => table[r]?.[c] ?? none))
  return { ...block, values: turn<Value>(block.values, null), formats: turn<string | undefined>(block.formats, undefined), rowKeys: block.columnKeys, columnKeys: block.rowKeys, waits: (row, column) => block.waits?.(column, row) === true, from: (top, left, bottom, right) => block.from(left, top, right, bottom) }
}
interface Shape { readonly heading: boolean; readonly labels: number }
const isDate = (block: CellBlock, r: number, c: number): boolean => { const code = block.formats[r]?.[c]; return code !== undefined && typeof block.values[r]?.[c] === 'number' && isDateFormat(readFormat(code)) }
export function shapeOf(block: CellBlock): Shape {
  const { values } = block, width = values[0]?.length ?? 0, top = values[0] ?? [], body = values.slice(1), corner = top[0] ?? null
  const waitsIn = (c: number): boolean => values.some((_, r) => block.waits?.(r, c) === true)
  const textual = (c: number, rows: readonly (readonly Value[])[]): boolean => rows.length > 0 && !waitsIn(c) && rows.every((r) => isBlank(r[c] ?? null) || isText(r[c] ?? null)) && rows.some((r) => isText(r[c] ?? null))
  const dated = (c: number): boolean => body.length > 1 && body.every((r, i) => isBlank(r[c] ?? null) || isDate(block, i + 1, c) || yearly(r[c] ?? null)) && body.some((r) => !isBlank(r[c] ?? null))
  const words = top.slice(1).length > 0 && top.slice(1).every((v) => isText(v) || isBlank(v)) && top.some(isText)
  const years = body.length > 0 && (isBlank(corner) || isText(corner)) && top.slice(1).length > 0 && top.slice(1).every((v, i) => yearly(v) || isDate(block, 0, i + 1) || isText(v)) && (textual(0, body) || dated(0))
  const heading = values.length > 1 && (words || years || (width === 1 && isText(corner))), rows = heading ? body : values
  let labels = 0
  while (labels < width - 1 && textual(labels, rows)) labels++
  if (labels === 0 && width > 1 && (dated(0) || (heading && isBlank(corner) && !top.slice(1).every(isBlank)))) labels = 1
  const outer = rows.map((r) => r[0] ?? null), groups = outer.some(isBlank) || new Set(outer).size < outer.length
  if (labels === 1 && groups && dated(0)) while (labels < width - 1 && textual(labels, rows)) labels++
  return { heading, labels }
}
const column = (block: CellBlock, c: number, from: number): Data => {
  const values = block.values.slice(from).map((r) => r[c] ?? null), codes = block.formats.slice(from).map((r) => r[c])
  return { values, ...formatsOf(values, codes), from: block.from(from, c, block.values.length - 1, c) }
}
function moreAcross(block: CellBlock): boolean {
  const { heading, labels } = shapeOf(block), rows = block.values.length - (heading ? 1 : 0), columns = (block.values[0]?.length ?? 0) - labels
  return columns > rows
}
function afterSpacers(block: CellBlock, from: number): number {
  const filled = block.values.findIndex((row, r) => r >= from && row.some((v, c) => !isBlank(v) || block.waits?.(r, c) === true))
  return filled === -1 ? from : filled
}
export interface FromCells { readonly data: NewData; readonly textsIgnored: number; readonly rowKeys: readonly number[] | undefined; readonly across: boolean }
export function tableFrom(block: CellBlock, seriesIn: SeriesIn | undefined, address = '', layout?: Shape): FromCells {
  const across = seriesIn === undefined ? moreAcross(block) : seriesIn === 'rows'
  const turned = across ? flipped(block) : block, { heading, labels: count } = layout ?? shapeOf(turned), start = afterSpacers(turned, heading ? 1 : 0), last = turned.values.length - 1
  const levels = Array.from({ length: count }, (_, i) => column(turned, i, start)), [first] = levels, numeric = count === 1 && first !== undefined && first.values.some((v) => typeof v === 'number') && first.values.every((v) => v === null || typeof v === 'number')
  const filled = levels.map((l, i) => l.values.map((v, r) => cellText(v, turned.formats[r + start]?.[i]))), from = count === 0 ? undefined : turned.from(start, 0, last, count - 1)
  const labels: RowLabels = count === 0 ? { kind: 'none', levels: [] } : numeric ? { kind: 'numbers', levels: [first.values], format: first.format, formats: first.formats, from } : count === 1 ? { kind: 'text', levels: filled, from } : { kind: 'levels', levels: filled.toReversed(), from }
  let textsIgnored = 0
  const series = Array.from({ length: (turned.values[0]?.length ?? 0) - count }, (_, i): NewSeries => {
    const c = i + count, data = column(turned, c, start), head = turned.values[0]?.[c] ?? null, code = turned.formats[0]?.[c]
    textsIgnored += data.values.filter(isText).length
    return { name: heading && !isBlank(head) ? headingName(head, code, turned.from(0, c, 0, c)) : undefined, values: { ...data, values: onlyNumbers(data.values) }, cells: { address, waits: data.values.some((_, r) => turned.waits?.(r + start, c) === true) } }
  }).filter((s, _, all) => s.cells?.waits === true || s.values.values.some((v) => v !== null) || all.length === 1)
  return { data: { kind: 'table', labels, series }, textsIgnored, rowKeys: turned.rowKeys?.slice(start), across }
}
export const cellText = (value: Value, format: string | undefined): string | null => (value === null || value === '' ? null : typeof value === 'number' ? formatNumber(value, format ?? 'General').text : value)
const headingName = (head: Value, code: string | undefined, from: string | undefined): Name => ({ text: cellText(head, code) ?? '', from })
