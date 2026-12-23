import { Amount, refuse } from '@office/core'
import { fileWidth, shownWidth } from '../model/column-width.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { Sheet } from '../model/workbook.ts'
import type { Positioned } from './binary-selection.ts'
import { columnRuns } from './column-sizes.ts'
import type { View } from './places.ts'
import { joinXls, long, words } from './xls-binary.ts'
import type { Biff } from './xls-records.ts'
import { binaryRecord } from './xlsb-output.ts'
import { invalidBinary } from './xlsb-records.ts'

const defaultWidth = 0xffffffff
const usualTwips = 300
const maxTwips = 8190
const maxWidth = 65535
function width(value: number) {
  if (value > maxWidth) invalidBinary('Invalid column width.')
  return shownWidth(value / 256)
}
function height(value: number) {
  if (value > maxTwips) invalidBinary('Invalid row height.')
  return value / 20
}
export function readDefaults(sheet: Sheet, body: Biff) {
  const flags = body.word(8)
  if ((flags & 2) !== 0) invalidBinary('Unsupported hidden worksheet.')
  const standard = body.long(0)
  if (standard !== defaultWidth) sheet.putPart('standardWidth', Amount.parse(width(standard)))
  sheet.putPart('standardHeight', Amount.parse(height(body.word(6))))
}
export function readColumns(sheet: Sheet, body: Biff, first: number, last: number) {
  const flags = body.word(16),
    hidden = (flags & 1) !== 0
  const size = (flags & 2) !== 0 ? width(body.long(8)) : undefined
  if (size === undefined && !hidden) return
  const line = LineSize.parse({ size, hidden, level: 0, folded: false })
  for (let i = first; i <= last; i++)
    sheet.putColumnSize(sheet.columns.keyAt(i + 1) ?? invalidBinary('Invalid column.'), line)
}
export function readHeight(sheet: Sheet, body: Biff, row: number) {
  const flags = body.byte(11),
    hidden = (flags & 16) !== 0
  const measured = height(body.word(8))
  const size = (flags & 32) !== 0 || measured !== sheet.parts.standardHeight ? measured : undefined
  if (size === undefined && !hidden) return
  sheet.putRowSize(
    sheet.rows.keyAt(row + 1) ?? invalidBinary('Invalid row.'),
    LineSize.parse({ size, hidden, level: 0, folded: false }),
  )
}
const units = (width: number) => Math.round(fileWidth(width) * 256)
const twips = (height: number) => Math.round(height * 20)
export function dimensions(view: View) {
  const { sheet } = view
  const { standardWidth, standardHeight } = sheet.parts
  const h = twips(standardHeight),
    w = units(standardWidth)
  if (h > maxTwips || h < 0 || w > maxWidth || w < 0)
    return refuse('unsupported', 'The default worksheet size exceeds XLSB limits')
  const columns: Uint8Array[] = []
  for (const { from, to, size } of columnRuns(view)) {
    if (size.size === undefined) continue
    const amount = units(size.size)
    if (amount > maxWidth || amount < 0) return refuse('unsupported', 'The column width exceeds XLSB limits')
    columns.push(binaryRecord(0x3c, long(from - 1), long(to - 1), long(amount), long(0), words(2)))
  }
  const rows = new Map<number, number>()
  for (const [key, size] of sheet.rowSizes) {
    const row = sheet.rows.positionOf(key)
    if (row === undefined || size.size === undefined) continue
    const amount = twips(size.size)
    if (amount > maxTwips || amount < 0) return refuse('unsupported', 'The row height exceeds XLSB limits')
    rows.set(row, amount)
  }
  const layout = joinXls([
    binaryRecord(
      0x1e5,
      long(Math.abs(standardWidth - 8.43) < 0.005 ? defaultWidth : w),
      words(8, h, h === usualTwips ? 0 : 1, 0),
    ),
    ...(columns.length === 0 ? [] : [binaryRecord(0x186), ...columns, binaryRecord(0x187)]),
  ])
  return { layout, rows, standard: h }
}
function rowHeader(
  row: number,
  custom: number | undefined,
  standard: number,
  cells: readonly Positioned[],
  start: number,
) {
  const spans: Uint8Array[] = []
  let left = -1,
    right = -1
  for (let i = start; i < cells.length; i++) {
    const next = cells[i]
    if (next === undefined || next.row !== row) break
    const column = next.column - 1
    if (column >>> 10 !== left >>> 10) {
      if (left >= 0) spans.push(long(left), long(right))
      left = column
    }
    right = column
  }
  if (left >= 0) spans.push(long(left), long(right))
  return binaryRecord(
    0,
    long(row - 1),
    long(0),
    words(custom ?? standard),
    Uint8Array.of(0, custom === undefined ? 0 : 32, 0),
    long(spans.length / 2),
    ...spans,
  )
}
export function* rowRecords(cells: readonly Positioned[], rows: ReadonlyMap<number, number>, standard: number) {
  const order = new Set(rows.keys())
  for (const { row } of cells) order.add(row)
  let start = 0
  for (const row of [...order].sort((a, b) => a - b)) {
    yield { row, header: rowHeader(row, rows.get(row), standard, cells, start) }
    while (cells[start]?.row === row) {
      const cell = cells[start++]
      if (cell !== undefined) yield cell
    }
  }
}
