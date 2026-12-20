import { OpenArtifact } from '@office/core'
import { shelfContext } from '@office/draw'
import { readWorkbook, sheet, valueAt } from '@office/sheet'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const labels = ['Open', 'Sales', 'Returns', 'Subtotal', 'Cost', 'Close']
const data = (subtotal: number | null, close: number | null) => ({ labels, series: [{ name: 'Step', values: [null, 30, -5, subtotal, -15, close] }] })
const totals = [1, 4, 6]

it('H02 identifies the closing anchor across blank subtotals and reversed categories [cap:TC05]', () => {
  for (const make of [chartIn.deck, chartIn.text]) {
    const work = make({ kind: 'bridge', totals, data: data(null, 110) })
    work.run('setAxis', { axis: 'labels', backwards: true })
    const opened = work.again(), read = opened.says(), { finance } = opened.chart().spec
    expect(read.rows[0]).toEqual(['Open', '100', 'yes'])
    expect(read.rows[3]).toEqual(['Subtotal', '125', 'yes'])
    expect(finance?.kind === 'bridge' && finance.steps.values).toEqual([null, 30, -5, null, -15, 110])
    expect.soft(read.notes).toContain('The opening total "Open" is calculated from "Close" in row 6. The source cell is blank.')
    const change = opened.run('setChartData', { data: data(null, 120) })
    expect(opened.again().says().rows[0]).toEqual(['Open', '110', 'yes'])
    expect(change.undo()).toBeUndefined()
    expect(opened.says()).toEqual(read)
  }
})

it('H03 offers a correction without changing conflicting explicit totals [cap:TC05]', () => {
  const work = chartIn.deck({ kind: 'bridge', totals, data: data(125, 111) })
  const before = work.again().says()
  expect(before.rows[0]).toEqual(['Open', '100', 'yes'])
  expect(before.rows[5]).toEqual(['Close', '111', 'yes'])
  expect.soft(before.notes).toContain('The opening total "Open" is calculated from "Subtotal" in row 4. The source cell is blank.')
  expect.soft(before.notes).toContain('The total "Close" in row 6 says 111, but the steps before it add up to 110. Clear the value in row 6 and keep it marked as a total to use 110.')
  const repair = work.run('setChartData', { data: data(125, null) })
  const after = work.again().says()
  expect(after.rows[5]).toEqual(['Close', '110', 'yes'])
  expect(after.notes.join(' ')).not.toContain('111')
  expect(repair.undo()).toBeUndefined()
  expect(work.again().says()).toEqual(before)
  for (let n = 0; n < 2; n++) work.run('setChartData', { data: data(125, null) })
  expect(work.again().says()).toEqual(after)
})

it('H16 leaves unanchored openings missing and accepts a literal zero as an anchor [cap:TC05]', () => {
  const work = chartIn.deck({ kind: 'bridge', totals, data: data(null, null) })
  const before = work.again().says()
  expect(before.rows[0]).toEqual(['Open', 'missing', 'yes'])
  expect.soft(before.notes).toContain('The opening total "Open" is missing. Enter an opening amount or a later numeric total to calculate it.')
  work.run('setChartData', { data: data(null, 0) })
  const read = work.again().says()
  expect(read.rows[0]).toEqual(['Open', '-10', 'yes'])
  expect(read.rows[5]).toEqual(['Close', '0', 'yes'])
  expect(read.notes.join(' ')).not.toContain('is missing')
})

it('H09 exports a reverse formula path before a numeric opening is cleared in Excel [cap:TC05]', () => {
  const work = chartIn.sheet({ kind: 'bridge', data: { labels: 'Sheet1!A2:A4', series: [{ name: 'Steps', values: 'Sheet1!B2:B4' }] } })
  const pack = work.pack(), helper = pack.text('xl/worksheets/sheet2.xml') ?? ''
  const headings = helper + (pack.text('xl/sharedStrings.xml') ?? '')
  expect(headings).toContain('Total?')
  expect(headings).toContain('Increase below zero')
  expect.soft(headings.includes('Back from total')).toBe(true)
  expect.soft(/ISNUMBER\([A-Z]+\d+\),[A-Z]+\d+-N\([A-Z]+\d+\)/.test(helper)).toBe(true)
  const opened = work.again()
  expect(opened.says().rows[0]).toEqual(['a', '10', 'yes'])
  opened.run('setCells', { at: 'Sheet1!B2', values: [[null], [-130], [-30]] })
  const recalculated = opened.again()
  expect(recalculated.says().rows[0]).toEqual(['a', '100', 'yes'])
  const { finance } = recalculated.chart().spec
  expect(finance?.kind === 'bridge' && finance.steps.values[0]).toBeNull()
})

it('H09 recalculates an exported opening without regenerating the bridge [cap:TC05]', () => {
  const work = chartIn.sheet({ kind: 'bridge', data: { labels: 'Sheet1!A2:A4', series: [{ name: 'Steps', values: 'Sheet1!B2:B4' }] } })
  const pack = work.pack()
  for (const path of ['xl/sharedStrings.xml', 'xl/worksheets/sheet2.xml']) {
    const text = pack.text(path)
    if (text?.includes('>Chart data<') === true) pack.setBytes(path, new TextEncoder().encode(text.replace('>Chart data<', '>Calculations<')))
  }
  const { book } = readWorkbook(pack.save(), { title: 'Steps', zone: 'UTC' })
  expect(book.sheets.map((s) => s.name)).toEqual(['Sheet1', 'Chart data'])
  const open = new OpenArtifact(sheet, sheet.save(book)), opening = () => valueAt(open.reader, "'Chart data'!F7")?.rows[0]?.[0]
  const change = (values: readonly (readonly (number | null)[])[]) => open.request([{ edit: 'setCells', at: 'Sheet1!B2', values }], shelfContext(), { now: '2026-12-19T00:00:00Z', fresh: 'no' })
  expect(opening()).toEqual({ kind: 'number', number: 10 })
  expect(change([[null], [-130], [-30]])).toHaveProperty('edits')
  expect(opening()).toEqual({ kind: 'number', number: 100 })
  expect(change([[0]])).toHaveProperty('edits')
  expect(opening()).toEqual({ kind: 'number', number: 0 })
})
