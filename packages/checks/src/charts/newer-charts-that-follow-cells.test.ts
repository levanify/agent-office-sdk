import { drawChart, loadFonts, plainTheme, type FontBook } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { readWorkbook, writeWorkbook } from '@office/sheet'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const page = { x: 0, y: 0, width: 480, height: 300 }
const kinds = ['funnel', 'treemap', 'sunburst'] as const
const made = (kind: string): ChartAtWork => chartIn.sheet({ kind, data: { range: 'Sheet1!A1:B4' } })
const cell = (work: ChartAtWork, at: string, value: number): void => {
  work.run('setCells', { at: `Sheet1!${at}`, values: [[value]] })
}
const numbers = (work: ChartAtWork): unknown => work.says().rows.map((row) => row.at(-1))
const now = '2026-12-18T10:00:00.000Z'
const chartPaths = (pack: OfficePackage): readonly string[] =>
  pack.paths.filter((p) => /\/charts\/chart[^/]*\.xml$/.test(p))
const chartText = (work: ChartAtWork): string => {
  const pack = work.pack()
  return pack.text(chartPaths(pack)[0] ?? '') ?? ''
}
const notes = (work: ChartAtWork): readonly string[] => drawChart(work.chart(), page, fonts, plainTheme()).notExact
const throughNames = (work: ChartAtWork): ChartAtWork =>
  work.altered((pack, chart) => {
    const cells: string[] = [],
      text = (pack.text(chart) ?? '').replaceAll(/<cx:f>([^<]*)<\/cx:f>/g, (_, at: string) => {
        cells.push(at)
        return `<cx:f>_xlchart.v1.${cells.length - 1}</cx:f>`
      }),
      names = cells.map((at, i) => `<definedName name="_xlchart.v1.${i}" hidden="1">${at}</definedName>`).join('')
    pack.setBytes(chart, new TextEncoder().encode(text))
    pack.setBytes(
      'xl/workbook.xml',
      new TextEncoder().encode(
        (pack.text('xl/workbook.xml') ?? '').replace('</sheets>', `</sheets><definedNames>${names}</definedNames>`),
      ),
    )
  })
const labels = (work: ChartAtWork): boolean => {
  const pack = work.pack(),
    path = pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) ?? ''
  return pack.text(path)?.includes('<cx:dataLabels') === true
}

describe('newer charts that follow cells', () => {
  it.each(kinds)(
    'H09 keeps the other numbers and the labels of a %s when one cell falls below zero [cap:SH-55]',
    (kind) => {
      const work = made(kind)
      cell(work, 'B3', -20)
      expect(numbers(work)).toEqual(['10', '-20', '30'])
      expect(labels(work)).toBe(true)
      const again = work.again()
      expect(numbers(again)).toEqual(['10', '-20', '30'])
      cell(again, 'B3', 20)
      expect(numbers(again)).toEqual(['10', '20', '30'])
      expect(labels(again)).toBe(true)
    },
  )
  it.each(kinds)('H09 keeps the labels of a %s whose cells are all zero for a while [cap:SH-55]', (kind) => {
    const work = made(kind)
    for (const at of ['B2', 'B3', 'B4']) cell(work, at, 0)
    const again = work.again()
    cell(again, 'B2', 7)
    expect(numbers(again)).toEqual(['7', '0', '0'])
    expect(labels(again)).toBe(true)
  })
  it.each(kinds)('H12 opens a %s that names its cells and holds no copy of the numbers [cap:SH-55]', (kind) => {
    const work = made(kind)
    work.run('setSeries', { series: 1, points: [{ point: 3, colour: '#445566' }] })
    const bare = work.altered(inXml((text) => text.replaceAll(/<cx:lvl\b[^>]*>.*?<\/cx:lvl>/gs, '')))
    expect(bare.says()).toMatchObject({ kind })
    expect(bare.says().rows).toEqual(work.says().rows)
    cell(bare, 'B2', 55)
    const again = bare.again()
    expect(numbers(again)).toEqual(['55', '20', '30'])
    expect(JSON.stringify(again.files().xml)).toContain('445566')
  })
  it.each(kinds)(
    'H09 leaves an error in a cell out of the numbers of a %s, and says that it is an error [cap:SH-55]',
    (kind) => {
      const work = made(kind)
      work.run('setCells', { at: 'Sheet1!B3', values: [['=1/0']] })
      const xml = chartText(work)
      expect(xml).toMatch(/<cx:numDim/)
      expect(xml.match(/<cx:numDim.*?<\/cx:numDim>/gs)?.join('')).not.toContain('#DIV/0!')
      expect(xml).toContain('<cx:pt idx="2">30</cx:pt>')
      expect(numbers(work)).toEqual(['10', '#DIV/0!', '30'])
      expect(JSON.stringify(notes(work))).not.toMatch(/missing/)
    },
  )
  it.each(['copied', 'clean', 'numbers'] as const)(
    'H12 leads a %s chart that Excel fed through hidden names to its cells [cap:SH-55]',
    (way) => {
      const work = throughNames(made('treemap'))
      if (way === 'copied') {
        work.run('copySheet', { sheet: 'Sheet1', name: 'Second' })
        const pack = work.pack(),
          texts = chartPaths(pack).map((path) => pack.text(path) ?? '')
        expect(texts).toHaveLength(2)
        expect(texts.filter((text) => text.includes('Second!$B$2:$B$4'))).toHaveLength(1)
        return
      }
      const { book } = readWorkbook(work.file(), { title: 'Charts', zone: 'UTC' }),
        pack = OfficePackage.open(writeWorkbook(book, { copy: way, now }).bytes)
      expect(chartPaths(pack).map((path) => pack.text(path))[0]).toContain('Sheet1!$B$2:$B$4')
    },
  )
})
