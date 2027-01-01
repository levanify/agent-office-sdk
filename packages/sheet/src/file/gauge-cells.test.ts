import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { chartSays, openChart, shelfContext, type Chart } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { chartsRead } from '../changing/book-charts.ts'
import { startCalculating } from '../calculator/start-calculating.ts'
import { settleWorkbook } from '../calculator/settle.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { emptyWorkbook, sheet as sheetType } from '../public.ts'
import { faultsIn, opened, partIn, pathsIn, written } from './made-file.ts'
import { readPackage } from './read-workbook.ts'

const context = shelfContext(),
  now = '2026-12-23T00:00:00Z'
function change(book: Workbook, edit: string, input: unknown): void {
  const ready = sheetType.listed(edit)?.prepare(book, input, context)
  expect(isRefusal(ready) ? ready.message : 'accepted').toBe('accepted')
  if (ready === undefined || isRefusal(ready)) return
  ready.run(book)
  settleWorkbook(book, { now, fresh: 'no' })
}
function gaugeBook(value: number | string = 72): Workbook {
  const book = emptyWorkbook('Scores')
  startCalculating(book)
  change(book, 'setCells', {
    at: 'Sheet1!A1',
    values: [
      ['', 'Score'],
      ['Now', value],
      ['Poor', 0],
      ['Fair', 50],
      ['Good', 80],
      ['Most', 100],
    ],
  })
  change(book, 'addChart', { on: 'Sheet1!D2', kind: 'gauge', name: 'Gauge', data: { range: 'Sheet1!A1:B6' } })
  return book
}
function chartIn(book: WorkbookReader): Chart | undefined {
  const [drawing] = book.sheets[0]?.parts.drawings ?? [],
    files = drawing === undefined ? undefined : chartsRead(book).charts.files(drawing.id),
    read = files === undefined ? undefined : openChart(files)
  return read?.kind === 'editable' ? read.chart : undefined
}
function facts(book: WorkbookReader) {
  const chart = chartIn(book),
    plot = chart?.spec.plot,
    rings = plot?.kind === 'rings' ? plot.series : []
  return {
    kind: chart?.spec.finance?.kind,
    value: rings.at(-1)?.values.values.map((v) => v ?? 0),
    text: rings.at(0)?.labels?.cells?.texts[0],
  }
}
const at = (value: number) => ({
  kind: 'gauge',
  value: [Math.min(value, 100), 100 - Math.min(value, 100), 0, 0, 100],
  text: String(value),
})
const raw = (bytes: Uint8Array): Workbook =>
  readPackage(OfficePackage.open(bytes), { title: 'Scores', zone: 'UTC' }).book
function changedOutside(bytes: Uint8Array, value: number): Uint8Array {
  const book = raw(bytes)
  startCalculating(book)
  change(book, 'setCells', { at: 'Sheet1!B2', values: [[value]] })
  return written(book).bytes
}

describe('gauges on cells', () => {
  it('H02 moves the indicator when the cell of its value changes, also past the maximum [cap:SH-55]', () => {
    const book = gaugeBook()
    expect(facts(book)).toEqual(at(72))
    change(book, 'setCells', { at: 'Sheet1!B2', values: [[31]] })
    expect(facts(book)).toEqual(at(31))
    change(book, 'setCells', { at: 'Sheet1!B2', values: [[140]] })
    expect(facts(book)).toEqual(at(140))
  })
  it('H02 follows a formula behind its value, and a limit that moves [cap:SH-55]', () => {
    const book = gaugeBook('=B5/2')
    expect(facts(book)).toEqual(at(40))
    change(book, 'setCells', { at: 'Sheet1!B5', values: [[90]] })
    expect(facts(book)).toEqual(at(45))
  })
  it('H02 draws nothing while the limits cross, and comes back when they are right again [cap:SH-55]', () => {
    const book = gaugeBook()
    change(book, 'setCells', { at: 'Sheet1!B6', values: [[10]] })
    expect(facts(book).value?.every((v) => v === 0)).toBe(true)
    change(book, 'setCells', { at: 'Sheet1!B6', values: [[100]] })
    expect(facts(book)).toEqual(at(72))
  })
  it('H09 stays a gauge in the file while its limits are wrong or its rows are gone, and draws again after [cap:SH-55]', () => {
    const crossed = gaugeBook()
    change(crossed, 'setCells', { at: 'Sheet1!B6', values: [[10]] })
    const back = opened(written(crossed).bytes)
    startCalculating(back)
    expect(facts(back)).toEqual({ kind: 'gauge', value: [0, 0, 0, 0, 0], text: 'Limits not in order' })
    change(back, 'setCells', { at: 'Sheet1!B6', values: [[100]] })
    expect(facts(back)).toEqual(at(72))
    const short = gaugeBook()
    change(short, 'deleteRows', { rows: ['Sheet1!4:6'] })
    expect(facts(short)).toEqual({ kind: 'gauge', value: [0, 0], text: 'Limits not in order' })
    expect(facts(opened(written(short).bytes))).toEqual(facts(short))
  })
  it('H09 comes back from an Excel file as the same gauge [cap:SH-55]', () => {
    const book = gaugeBook(),
      { bytes } = written(book)
    expect(faultsIn(bytes)).toEqual([])
    expect(facts(opened(bytes))).toEqual(at(72))
    const [before, after] = [chartIn(book), chartIn(opened(bytes))]
    expect(before).toBeDefined()
    expect(after === undefined ? undefined : chartSays(after)).toEqual(
      before === undefined ? undefined : chartSays(before),
    )
  })
  it('H02 leaves its parts as formulas, so that Excel moves the indicator too [cap:SH-55]', () => {
    const { bytes } = written(gaugeBook()),
      parts = pathsIn(bytes).filter((path) => /charts\/chart\d+\.xml$/.test(path))
    expect(parts).toHaveLength(1)
    for (const path of parts) expect(partIn(bytes, path)).not.toMatch(/<c:numLit>|<c:strLit>/)
    for (const value of [31, 140]) {
      const outside = changedOutside(bytes, value)
      expect(facts(raw(outside)).value).toEqual(at(value).value)
      expect(facts(raw(outside)).text).toBe(String(value))
      expect(facts(opened(outside))).toEqual(at(value))
    }
  })
})
