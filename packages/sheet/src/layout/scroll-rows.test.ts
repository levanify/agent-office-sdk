import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { Amount } from '@office/core'
import { loadFonts } from '@office/draw'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { columnKey, rowKey, type RowKey } from '../model/ids.ts'
import { FormatRule } from '../model/sheet-parts.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import type { SheetReader } from '../model/workbook.ts'
import { SheetMetrics } from './sheet-metrics.ts'
import { viewInstructions } from './view.ts'

it('R03 scrolling limits whole row reads and follows edits to values and conditional formats [cap:GATE-530]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const book = writtenWorkbook({ sheets: { One: { A1: 'Pinned', B4: 'Wide label across three columns', E5: 8 } } })
  const [sheet] = book.sheets
  if (sheet === undefined) throw new Error('Missing sheet')
  book.putPart(sheet.id, 'view', {
    ...sheet.parts.view,
    frozenRows: Schema.decodeUnknownSync(Amount)(1),
    frozenColumns: Schema.decodeUnknownSync(Amount)(1),
  })
  const style = book.numberOfStyle(
    Schema.decodeUnknownSync(CellStyle)({
      ...plainStyle(),
      fill: { pattern: 'solid', colour: { rgb: '#CCEEFF' } },
      borders: { left: { kind: 'dashed' }, bottom: { kind: 'thin' } },
    }),
  )
  const write = (r: number, value: number): void => {
    book.putCell(sheet.id, rowKey(r), columnKey(5), {
      typed: value,
      style,
      rich: undefined,
      formula: undefined,
      result: undefined,
      spilledFrom: undefined,
    })
  }
  for (let r = 2; r <= 12; r++) write(r, r)
  const read = new Set<RowKey>()
  const reader: SheetReader = {
    id: sheet.id,
    rows: sheet.rows,
    columns: sheet.columns,
    rowSizes: sheet.rowSizes,
    columnSizes: sheet.columnSizes,
    part: sheet.part,
    cell: sheet.cell,
    rowsTouched: sheet.rowsTouched,
    columnsTouched: sheet.columnsTouched,
    name: sheet.name,
    visibility: sheet.visibility,
    get parts() {
      return sheet.parts
    },
    get filledRows() {
      return sheet.filledRows
    },
    get used() {
      return sheet.used
    },
    cellsIn: (row) => {
      read.add(row)
      return sheet.cellsIn(row)
    },
  }
  const metrics = new SheetMetrics(book, reader, fonts)
  const verify = (top: number, left = 0): void => {
    const window = { top, left, width: 300, height: metrics.rows.end(9) }
    const actual = viewInstructions(book, reader, window, metrics)
    expect(actual).toEqual(viewInstructions(book, sheet, window, new SheetMetrics(book, sheet, fonts)))
  }
  verify(0)
  read.clear()
  const step = metrics.rows.size(2)
  verify(step)
  expect(read.size).toBeLessThanOrEqual(2)
  verify(step / 2)
  verify(step, metrics.columns.size(2))
  verify(0)
  const colourRange = book.find('E2:E12')?.area
  if (colourRange === undefined) throw new Error('Missing colour range')
  book.putPart(sheet.id, 'formatRules', [
    Schema.decodeUnknownSync(FormatRule)({
      id: 'e_1',
      kind: 'colorScale',
      priority: 1,
      stop: false,
      formulas: [],
      areas: [colourRange],
      stops: [
        { at: 'min', colour: { rgb: '#000000' } },
        { at: 'max', colour: { rgb: '#FFFFFF' } },
      ],
    }),
  ])
  metrics.changed()
  verify(0)
  write(12, 1000)
  metrics.changed('cells')
  verify(0)
  write(5, 900)
  metrics.changed('cells')
  verify(0)
  book.putPart(sheet.id, 'formatRules', [])
  metrics.changed()
  verify(0)
  book.putRowSize(sheet.id, rowKey(3), {
    size: undefined,
    hidden: true,
    level: Schema.decodeUnknownSync(Amount)(0),
    folded: false,
    style: undefined,
  })
  metrics.changed('sizes')
  verify(0)
  verify(step)
  const area = book.find('B4:D6')?.area
  if (area === undefined) throw new Error('Missing merge')
  book.putPart(sheet.id, 'merges', [area])
  metrics.changed()
  verify(0)
  verify(metrics.rows.end(4))
  verify(step, metrics.columns.size(2))
})
