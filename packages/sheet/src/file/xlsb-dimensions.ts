import { Schema } from 'effect'
import { Amount, isRefusal } from '@office/core'
import { shownWidth } from '../model/column-width.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import type { Sheet } from '../model/workbook.ts'
import {
  binaryLines,
  mostTwips,
  mostUnits,
  readLine,
  readSummary,
  usualSummary,
  type BinaryLines,
  type BinaryRow,
} from './binary-lines.ts'
import type { Positioned } from './binary-selection.ts'
import type { View } from './places.ts'
import { joinXls, long, words } from './xls-binary.ts'
import type { Biff } from './xls-records.ts'
import { binaryRecord } from './xlsb-output.ts'
import { invalidBinary } from './xlsb-records.ts'

const defaultWidth = 0xffffffff
const limits = { format: 'XLSB', usualTwips: 300, lastRow: mostRows, lastColumn: mostColumns } as const
function width(value: number) {
  if (value > mostUnits) invalidBinary('Invalid column width.')
  return shownWidth(value / 256)
}
function height(value: number) {
  if (value > mostTwips) invalidBinary('Invalid row height.')
  return value / 20
}
export function readProperties(sheet: Sheet, body: Biff) {
  readSummary(sheet, body.word(0))
}
export function readDefaults(sheet: Sheet, body: Biff) {
  const flags = body.word(8)
  if ((flags & 2) !== 0) invalidBinary('Unsupported hidden worksheet.')
  const standard = body.long(0)
  if (standard !== defaultWidth) sheet.putPart('standardWidth', Schema.decodeUnknownSync(Amount)(width(standard)))
  sheet.putPart('standardHeight', Schema.decodeUnknownSync(Amount)(height(body.word(6))))
}
export function readColumns(sheet: Sheet, body: Biff, first: number, last: number) {
  const flags = body.word(16)
  const line = readLine({
    size: (flags & 2) !== 0 ? width(body.long(8)) : undefined,
    isMeasured: false,
    level: (flags >> 8) & 7,
    isHidden: (flags & 1) !== 0,
    isFolded: (flags & 0x1000) !== 0,
  })
  if (line === undefined) return
  for (let i = first; i <= last; i++)
    sheet.putColumnSize(sheet.columns.keyAt(i + 1) ?? invalidBinary('Invalid column.'), line)
}
export function readHeight(sheet: Sheet, body: Biff, row: number) {
  const flags = body.byte(11),
    isChosen = (flags & 32) !== 0,
    measured = height(body.word(8))
  const line = readLine({
    size: isChosen || measured !== sheet.parts.standardHeight ? measured : undefined,
    isMeasured: !isChosen,
    level: flags & 7,
    isHidden: (flags & 16) !== 0,
    isFolded: (flags & 8) !== 0,
  })
  if (line !== undefined) sheet.putRowSize(sheet.rows.keyAt(row + 1) ?? invalidBinary('Invalid row.'), line)
}
const properties = (summary: number) =>
  binaryRecord(
    0x93,
    words(0x409 | summary),
    Uint8Array.of(2, 0, 64, 0, 0, 0, 0, 0, 0),
    long(0xffffffff),
    long(0xffffffff),
    long(0),
  )
export function dimensions(view: View) {
  const lines = binaryLines(view, limits)
  if (isRefusal(lines)) return lines
  const { deepest } = lines
  const columns = lines.columns.map(({ from, to, units, isChosen, level, isFolded }) =>
    binaryRecord(
      0x3c,
      long(from - 1),
      long(to - 1),
      long(units),
      long(0),
      words((isChosen ? 2 : 0) | (level << 8) | (isFolded ? 0x1000 : 0)),
    ),
  )
  const layout = joinXls([
    binaryRecord(
      0x1e5,
      long(lines.isWider ? lines.units : defaultWidth),
      words(8, lines.twips, Number(lines.isTaller), deepest.rows | (deepest.columns << 8)),
    ),
    ...(columns.length === 0 ? [] : [binaryRecord(0x186), ...columns, binaryRecord(0x187)]),
  ])
  return {
    properties: lines.summary === usualSummary ? new Uint8Array() : properties(lines.summary),
    layout,
    lines,
  }
}
function rowHeader(
  row: number,
  own: BinaryRow | undefined,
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
    words(own?.twips ?? standard),
    Uint8Array.of(0, (own?.level ?? 0) | (own?.isFolded === true ? 8 : 0) | (own?.isChosen === true ? 32 : 0), 0),
    long(spans.length / 2),
    ...spans,
  )
}
export function* rowRecords(cells: readonly Positioned[], { rows, twips }: BinaryLines) {
  const order = new Set(rows.keys())
  for (const { row } of cells) order.add(row)
  let start = 0
  for (const row of [...order].sort((a, b) => a - b)) {
    yield { row, header: rowHeader(row, rows.get(row), twips, cells, start) }
    while (cells[start]?.row === row) {
      const cell = cells[start++]
      if (cell !== undefined) yield cell
    }
  }
}
