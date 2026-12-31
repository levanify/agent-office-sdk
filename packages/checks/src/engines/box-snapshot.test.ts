import { readFile } from 'node:fs/promises'
import { Result, Schema } from 'effect'
import { readAs, isRefusal, LocalSession, type Refusal } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { drawChart, loadFonts, plainTheme, type DrawnChart } from '@office/draw'
import { child } from '@office/ooxml'
import { sheet, workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { chartInFile } from '../charts/uploaded-chart.ts'

function done<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
function host() {
  let n = 0
  return {
    context: () => ({
      author: 'local',
      now: '2026-12-21T00:00:00.000Z',
      ids: { next: () => 'sample' + ++n },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
const input = {
  edit: 'addChart',
  name: 'Spread',
  on: 'Sheet1!D2',
  kind: 'scatter',
  title: 'Margins',
  snapshotBox: { median: 'exclude' },
  data: { series: [{ values: 'Sheet1!A1:A9' }] },
} as const
const sample = {
  edit: 'setCells',
  at: 'Sheet1!A1',
  values: [[20], [3], [1], [4], [null], ['unreported'], [6], [2], [5]],
}
const name = 'Sheet1!Spread'
function bytes(book: { readonly save: () => Uint8Array | Refusal }) {
  const copy = workbooks.open(done(book.save()), host())
  try {
    return done(copy.exportOffice()).bytes
  } finally {
    copy.dispose()
  }
}
function paths(list: DrawnChart['instructions']): readonly string[] {
  return list.flatMap((i) =>
    i.kind === 'clip' || i.kind === 'group'
      ? paths(i.inside)
      : i.kind === 'path' && i.stroke !== undefined && i.stroke.width >= 1.5
        ? [i.path]
        : [],
  )
}
function box(file: Uint8Array) {
  const chart = chartInFile.sheet(file, name).chart(),
    { plot } = chart.spec
  if (plot.kind !== 'dots' || plot.sized) throw new Error('Need a scatter chart')
  expect(chart.spec.legend).toBeUndefined()
  expect(plot.first.x.hidden).toBe(true)
  const marks = plot.series.map((s) => ({
    name: s.name?.text,
    x: s.x.values,
    y: s.y.values,
    marker: child(s.marker, 'c:symbol')?.attributes['val'],
    line: child(child(s.look, 'a:ln'), 'a:noFill') === undefined,
  }))
  return { chart, marks }
}
it('H14 plots half samples without the median as editable box, whisker and outlier marks through undo and XLSX reopening [cap:SH-58] [cap:CMD-SPREADSHEET-ADD-CHART]', async () => {
  const book = new LocalSession(sheet, sheet.empty('Summary'), host())
  try {
    done(book.edit([sample]))
    const before = book.revision
    for (const invalid of [
      { ...input, kind: 'line' },
      { ...input, snapshotBins: 5 },
      { ...input, data: { series: [{ values: [2] }, { values: [12] }] } },
      { ...input, data: { series: [{ values: 'Sheet1!A1:B3' }] } },
      { ...input, data: { artifact: 'external', series: [{ values: 'Sheet1!A1:A9' }] } },
    ])
      expect(book.edit([invalid])).toHaveProperty('refused')
    expect(book.revision).toBe(before)
    expect(book.edit([input])).toMatchObject({ kind: 'edit' })
    const first = box(bytes(book))
    expect(first.marks).toEqual([
      { name: 'Quartiles', x: [0.75, 1.25, 1.25, 0.75, 0.75], y: [2, 2, 6, 6, 2], marker: 'none', line: true },
      { name: 'Median', x: [0.75, 1.25], y: [4, 4], marker: 'none', line: true },
      { name: 'Lower whisker', x: [1, 1, 0.875, 1.125], y: [2, 1, 1, 1], marker: 'none', line: true },
      { name: 'Upper whisker', x: [1, 1, 0.875, 1.125], y: [6, 6, 6, 6], marker: 'none', line: true },
      { name: 'Outliers', x: [1], y: [20], marker: 'circle', line: false },
    ])
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    const shown = drawChart(first.chart, { x: 0, y: 0, width: 480, height: 300 }, fonts, plainTheme(), 'sheet')
    expect(shown.notExact).toEqual([])
    expect(paths(shown.instructions).length).toBeGreaterThanOrEqual(4)
    done(book.undo())
    expect(book.revision).toBe(before + 2)
    done(book.redo())
    expect(box(bytes(book)).marks).toEqual(first.marks)
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[100]] }]))
    expect(box(bytes(book)).marks).toEqual(first.marks)
    const again = done(workbooks.importOffice(bytes(book), 'Summary.xlsx', host()))
    try {
      done(again.edit([{ edit: 'setSeries', chart: name, series: 'Median', colour: '#A52134' }]))
      const after = box(done(again.exportOffice()).bytes)
      expect(after.marks).toEqual(first.marks)
      expect(after.chart.spec.plot).not.toEqual(first.chart.spec.plot)
    } finally {
      again.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('H14 includes the median in both halves when selected and separates both tails of even samples [cap:SH-58] [cap:CMD-SPREADSHEET-ADD-CHART]', () => {
  const book = new LocalSession(sheet, sheet.empty('Summary'), host())
  try {
    const add = { ...input, snapshotBox: { median: 'include' } }
    done(book.edit([sample]))
    expect(book.edit([add])).toMatchObject({ kind: 'edit' })
    expect(box(bytes(book)).marks[0]?.y).toEqual([2.5, 2.5, 5.5, 5.5, 2.5])
    done(book.undo())
    done(book.edit([{ ...add, data: { series: [{ values: [100, 1, 2, 3, 4, -12, 5, 6, 7, 8] }] } }]))
    expect(box(bytes(book)).marks.map((m) => m.y)).toEqual([
      [2, 2, 7, 7, 2],
      [4.5, 4.5],
      [2, 1, 1, 1],
      [7, 8, 8, 8],
      [-12, 100],
    ])
    done(book.undo())
    done(book.edit([{ ...add, data: { series: [{ values: [9, 9, 9] }] } }]))
    expect(box(bytes(book)).marks.map((m) => m.y)).toEqual([
      [9, 9, 9, 9, 9],
      [9, 9],
      [9, 9, 9, 9],
      [9, 9, 9, 9],
    ])
  } finally {
    book.dispose()
  }
})
it('H14 offers a static box sample only on the spreadsheet addChart command [cap:SH-58] [cap:CMD-SPREADSHEET-ADD-CHART]', () => {
  const candidate = { on: input.on, data: input.data, kind: input.kind, snapshotBox: input.snapshotBox },
    takes = (schema: Schema.Codec<unknown, unknown> | undefined): boolean =>
      schema !== undefined && Result.isSuccess(readAs(schema, candidate))
  expect(takes(deck.listed('addChart')?.input)).toBe(false)
  expect(takes(doc.listed('addChart')?.input)).toBe(false)
  expect(takes(sheet.listed('addChart')?.input)).toBe(true)
})
