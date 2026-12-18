import { isRefusal } from '@office/core'
import { chartSays, openChart, shelfContext, type ChartSays } from '@office/draw'
import { chartsRead, emptyWorkbook, readWorkbook, sheet, writeWorkbook, type Workbook } from '@office/sheet'
import { describe, expect, it } from 'vitest'

const context = shelfContext()
function run(book: Workbook, name: string, input: unknown): void {
  const ready = sheet.listed(name)?.prepare(book, input, context), done = ready === undefined || isRefusal(ready) ? ready : ready.run(book)
  if (done === undefined || isRefusal(done)) throw new Error(`${name} did not happen: ${JSON.stringify(done)}`)
}
function filled(values: readonly (readonly (string | number)[])[]): Workbook { const book = emptyWorkbook('Charts'); run(book, 'setCells', { at: 'Sheet1!A1', values }); return book }
const add = (book: Workbook, kind: string, data: unknown): void => { run(book, 'addChart', { on: 'Sheet1!M2', kind, data }) }
function rows(book: Workbook): ChartSays['rows'] {
  const { charts } = chartsRead(book), at = charts.find('Sheet1!Chart 1'), files = isRefusal(at) ? undefined : charts.files(at), found = files === undefined ? undefined : openChart(files)
  return found?.kind === 'editable' ? chartSays(found.chart).rows : []
}
const again = (book: Workbook): ChartSays['rows'] => rows(readWorkbook(writeWorkbook(book, { copy: 'full', now: context.now }).bytes, { title: 'Charts', zone: 'UTC' }).book)

describe('the rows of a chart on a sheet', () => {
  it.each([[[['', 'Cloud', 'Devices'], ['2021', 1, 10], ['2022', 3, 20]], 'A1:C3'], [[['', 'Cloud', 'Devices'], ['2021', 1, 10], ['', '', ''], ['2023', 3, 20]], 'A1:C4']] as const)('H02 the average of the totals follows a cell in the same change, %#', (values, range) => {
    const book = filled(values)
    add(book, 'stacked_with_totals', { range: `Sheet1!${range}` })
    run(book, 'addSeries', { chart: 'Sheet1!Chart 1', straight: { averageOf: 3 } })
    expect(again(book)).toEqual(rows(book))
    run(book, 'setCells', { at: 'Sheet1!B2', values: [[101]] })
    expect(rows(book)[0]).toEqual(['2021', '101', '10', '111', '67'])
    expect(again(book)).toEqual(rows(book))
  })
  it('H03 keeps two levels of labels when one row is left to see', () => {
    const book = filled([['', '', 'Cloud'], ['2021', 'Q1', 1], ['', 'Q2', 2]])
    add(book, 'column', { range: 'Sheet1!A1:C3' })
    run(book, 'setHidden', { rows: ['Sheet1!2:2'], hidden: true })
    expect(rows(book)).toEqual([['Q2', '2']])
    expect(again(book)).toEqual([['Q2', '2']])
  })
  it('H03 keeps its numbers when the cells of two levels of labels are deleted and a row is hidden', () => {
    const book = filled([['', '', 'Cloud'], ['2021', 'Q1', 1], ['', 'Q2', 2], ['', 'Q3', 3]])
    add(book, 'column', { range: 'Sheet1!A1:C4' })
    run(book, 'deleteColumns', { columns: ['Sheet1!A:B'] })
    run(book, 'setHidden', { rows: ['Sheet1!3:3'], hidden: true })
    expect(rows(book)).toEqual([['2021 Q1', '1'], ['Q3', '3']])
    expect(again(book)).toEqual(rows(book))
  })
  it('H03 shows every size of a bubble when only the sizes got more rows', () => {
    const book = filled([[1, 10, 5], [2, 20, 6]])
    add(book, 'bubble', { points: [{ name: 'Deals', x: 'Sheet1!A1:A2', y: 'Sheet1!B1:B2', size: 'Sheet1!C1:C2' }] })
    for (const column of ['A', 'B']) run(book, 'moveCells', { from: `Sheet1!${column}1:${column}2`, to: `Sheet1!${column}40` })
    run(book, 'insertRows', { before: 'Sheet1!2', count: 1 })
    expect(rows(book)).toHaveLength(3)
    expect(again(book)).toEqual(rows(book))
  })
  it('H16 keeps a typed number with its row when a range elsewhere has more rows', () => {
    const book = filled([['', 'Cloud', 'Devices'], ['2021', 1, 10], ['2022', 2, 20], ['2023', 3, 30]])
    add(book, 'column', { range: 'Sheet1!A1:C4' })
    run(book, 'addSeries', { chart: 'Sheet1!Chart 1', data: { series: [{ name: 'Plan', values: [7, 8, 9] }] } })
    run(book, 'moveCells', { from: 'Sheet1!C1:C4', to: 'Sheet1!C3' })
    run(book, 'deleteRows', { rows: ['Sheet1!2:2'] })
    expect(rows(book).map((r) => r[3])).toEqual(['8', '9', 'missing'])
    expect(again(book)).toEqual(rows(book))
  })
})
