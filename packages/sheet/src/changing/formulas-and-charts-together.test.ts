import { describe, expect, it } from 'vitest'
import { isRefusal, type Recorded } from '@office/core'
import { chartSays, openChart, type Chart } from '@office/draw'
import { emptyWorkbook, saveSnapshot } from '../public.ts'
import { chartsRead } from './book-charts.ts'
import { atNine, calculated, contextOf, copyOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { writeWorkbook } from '../file/write-workbook.ts'
import { readWorkbook } from '../file/read-workbook.ts'
import { randomEdit, randomFrom } from './random-edits.ts'
import { stateText } from './state-text.ts'
import type { WorkbookReader } from '../model/workbook.ts'

const blank = (): OpenSheet => openSheet(saveSnapshot(emptyWorkbook('Plan')))
const table = { edit: 'setCells', at: 'Sheet1!A1', values: [['Year', 'Sales', 'Cost'], [2024, 100, '=B2*0.6'], ['=A2+1', '=B2*1.1', '=B3*0.6'], ['=A3+1', '=B3*1.1', '=B4*0.6']] }
const says = (book: WorkbookReader): readonly string[] => {
  const { charts } = chartsRead(book)
  return book.sheets.flatMap((s) => s.parts.drawings).flatMap((d) => { const files = d.kind === 'chart' ? charts.files(d.id) : undefined, opened = files === undefined ? undefined : openChart(files); return opened?.kind === 'editable' ? [JSON.stringify(chartSays(opened.chart))] : [] })
}
const charts = (book: WorkbookReader): readonly Chart[] => book.sheets.flatMap((s) => s.parts.drawings).flatMap((d) => { const files = chartsRead(book).charts.files(d.id), opened = files === undefined ? undefined : openChart(files); return opened?.kind === 'editable' ? [opened.chart] : [] })
const numbers = (book: WorkbookReader): readonly unknown[] => charts(book).map(({ spec }) => (spec.plot.kind === 'axes' ? { rows: spec.plot.rows.labels.levels[0], lines: spec.plot.groups.flatMap((g) => g.series).map((s) => s.values.values.map((v) => (typeof v === 'number' ? Math.round(v * 100) / 100 : v))) } : spec.plot.kind))
const text = (book: WorkbookReader): string => stateText(book, 'trusted')

function undoneAndDoneAgain(file: OpenSheet, start: Uint8Array, change: Recorded): void {
  const after = text(file.reader), other = openSheet(start), before = text(other.reader)
  other.replay(change)
  expect(text(other.reader)).toBe(after)
  file.takeBack(change)
  expect(text(file.reader)).toBe(before)
  file.replay(change)
  expect(text(file.reader)).toBe(after)
}

describe('a table of formulas and its chart in one call', () => {
  it.each(['column', 'line', 'stacked_with_totals', 'growth_line', 'pie'])('H02 draws the results that the same call works out: %s', (kind) => {
    const file = blank(), start = file.save(), change = done(file.request([table, { edit: 'addChart', on: 'Sheet1!E2', kind, data: { range: 'Sheet1!A1:C4' } }], contextOf(), atNine))
    const later = blank()
    done(later.request([table], contextOf(), atNine))
    done(later.request([{ edit: 'addChart', on: 'Sheet1!E2', kind, data: { range: 'Sheet1!A1:C4' } }], contextOf('u_1', 'm'), atNine))
    expect(numbers(file.reader)).toEqual(numbers(later.reader))
    expect(says(file.reader)).toEqual(says(later.reader))
    const saved = readWorkbook(writeWorkbook(file.reader, { copy: 'full', now: '2026-12-19T09:00:00Z' }).bytes, { title: 'Plan', zone: 'UTC' }).book
    expect(numbers(saved)).toEqual(numbers(later.reader))
    undoneAndDoneAgain(file, start, change)
  })
  it('H02 sees the years that formulas make as the labels of the rows', () => {
    const file = blank()
    done(file.request([table, { edit: 'addChart', on: 'Sheet1!E2', kind: 'column', data: { range: 'Sheet1!A1:C4' } }], contextOf(), atNine))
    expect(numbers(file.reader)).toEqual([{ rows: [2024, 2025, 2026], lines: [[100, 110, 121], [60, 66, 72.6]] }])
  })
  it('H03 gives a chart other cells, and one more series, that the same call fills', () => {
    const file = blank()
    done(file.request([table, { edit: 'addChart', on: 'Sheet1!E2', kind: 'column', data: { range: 'Sheet1!A1:B4' } }], contextOf(), atNine))
    const start = file.save(), [drawing] = file.reader.sheets[0]?.parts.drawings ?? [], chart = `Sheet1!${drawing?.name ?? ''}`
    const change = done(file.request([
      { edit: 'setCells', at: 'Sheet1!H1', values: [['Year', 'Profit'], ['=A2', '=B2-C2'], ['=A3', '=B3-C3'], ['=A4', '=B4-C4']] }, { edit: 'setChartData', chart, data: { range: 'Sheet1!H1:I4' } },
      { edit: 'setCells', at: 'Sheet1!J1', values: [['Tax'], ['=I2*0.25'], ['=I3*0.25'], ['=I4*0.25']] }, { edit: 'addSeries', chart, data: { series: [{ name: '=Sheet1!J1', values: 'Sheet1!J2:J4' }] } }, { edit: 'setCells', at: 'Sheet1!B2', values: [[200]] },
    ], contextOf('u_1', 'm'), atNine))
    expect(numbers(file.reader)).toEqual([{ rows: [2024, 2025, 2026], lines: [[80, 88, 96.8], [20, 22, 24.2]] }])
    undoneAndDoneAgain(file, start, change)
  })
  it('H02 leaves nothing behind when a later edit of the call is refused', () => {
    const file = blank()
    done(file.request([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Kept', 5, '=B1*2']] }], contextOf(), atNine))
    const before = text(file.reader)
    expect(file.request([{ edit: 'setCells', at: 'Sheet1!B1', values: [[7, '=B1*3', '=SEQUENCE(2)']] }, { edit: 'addChart', on: 'Sheet1!E2', kind: 'pie', data: { range: 'Sheet1!A1:C1' } }, { edit: 'setCells', at: 'Nowhere!A1', values: [[1]] }], contextOf('u_1', 'm'), atNine)).toMatchObject({ index: 2 })
    expect(text(file.reader)).toBe(before)
    done(file.request([{ edit: 'setCells', at: 'Sheet1!B1', values: [[8]] }], contextOf('u_1', 'k'), atNine))
    expect(numbers(file.reader)).toEqual([])
    expect(copyOf(file.reader).sheets[0]?.filledRows.size).toBe(1)
  })
  it.each([['addChart', { on: 'Sheet1!E9', kind: 'line', data: { range: 'Sheet1!L1:M4' } }, 'Sheet1!L1:M4'], ['addChart', { on: 'Sheet1!E9', kind: 'scatter', data: { points: [{ x: 'Sheet1!B2:B4', y: 'Sheet1!L2:L4' }] } }, 'Sheet1!L2:L4'], ['setChartData', { data: { labels: 'Sheet1!A2:A4', series: [{ values: 'Sheet1!L2:L4' }, { values: 'Sheet1!M2:M4' }] } }, 'Sheet1!L2:L4, Sheet1!M2:M4'], ['addSeries', { data: { series: [{ values: 'Sheet1!M2:M4' }] } }, 'Sheet1!M2:M4']] as const)('H02 refuses cells without numbers and without formulas, and names them: %s', (edit, input, cells) => {
    const file = blank()
    done(file.request([table, { edit: 'addChart', on: 'Sheet1!E2', kind: 'column', name: 'Plan', data: { range: 'Sheet1!A1:C4' } }], contextOf(), atNine))
    const said = file.request([{ edit: 'setCells', at: 'Sheet1!L1', values: [['only', 'words']] }, { edit, ...(edit === 'addChart' ? {} : { chart: 'Sheet1!Plan' }), ...input }], contextOf('u_1', 'm'), atNine)
    expect(said).toMatchObject({ index: 1, refusal: { refused: 'no_numbers' } })
    expect('refusal' in said && isRefusal(said.refusal) ? said.refusal.message : '').toContain(cells)
  })
  it.each([1, 2, 3, 4, 5, 6, 7, 8])('H03 A10 takes back calls in which charts stand between random edits (%i)', (seed) => {
    const random = randomFrom(seed * 104_729), file = openSheet(calculated())
    let between = 0
    for (let n = 0; n < 40; n++) {
      const start = file.save(), before = text(file.reader), chart = (on: string) => ({ edit: 'addChart', on, kind: 'column', data: { range: 'Revenue!A1:D6', oldIsFine: true } })
      const change = file.request([randomEdit(random), chart('Revenue!AA2'), randomEdit(random), chart('Revenue!AA30'), randomEdit(random)], contextOf('u_1', `s${n}x`), atNine)
      if ('refusal' in change) { expect(text(file.reader)).toBe(before); continue }
      between++
      undoneAndDoneAgain(file, start, change)
    }
    expect(between).toBeGreaterThan(0)
  })
})
