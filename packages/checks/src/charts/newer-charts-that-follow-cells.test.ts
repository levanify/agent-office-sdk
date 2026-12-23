import { drawChart, loadFonts, openChart, plainTheme, type FontBook } from '@office/draw'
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

const withoutCopies = (text: string): string => text.replaceAll(/<cx:lvl\b[^>]*>.*?<\/cx:lvl>/gs, '')
const grouped = [
  ['Group', 'Item', 'Sales'],
  ['X', 'a', 4],
  ['X', 'b', 3],
  ['Y', 'c', 2],
  ['Y', 'd', 1],
]
const turned = grouped[0]?.map((_, i) => grouped.map((row) => row[i] ?? '')) ?? []
const tables = [
  ['down', grouped, 'Sheet1!A10:C14'],
  ['across', turned, 'Sheet1!A10:E12'],
  ['down with two items', grouped.slice(0, 3), 'Sheet1!A10:C12'],
  ['across with two items', turned.map((row) => row.slice(0, 3)), 'Sheet1!A10:C12'],
] as const

describe('newer charts that follow cells', () => {
  for (const kind of ['treemap', 'sunburst'])
    for (const [way, table, range] of tables)
      it.each(['addresses', 'hidden names'])(
        `H12 opens a ${kind} with groups ${way} that holds no copy of its cells, through %s [cap:SH-55]`,
        (through) => {
          const work = made(kind)
          work.run('setCells', { at: 'Sheet1!A10', values: table })
          work.run('setChartData', {
            data: { range, seriesIn: way.startsWith('down') ? 'columns' : 'rows' },
          })
          const wanted = work.says().rows
          expect(JSON.stringify(wanted)).toMatch(/X.*a.*X.*b/)
          const bare = work.altered(inXml(withoutCopies)),
            opened = through === 'addresses' ? bare : throughNames(bare)
          expect(opened.says().rows).toEqual(wanted)
          opened.run('setChartText', { title: 'Sales by group' })
          expect(opened.says().rows).toEqual(wanted)
          expect(opened.again().says().rows).toEqual(wanted)
        },
      )
  it.each([...kinds.map((kind) => ['deck', kind] as const), ...kinds.map((kind) => ['text', kind] as const)])(
    'H12 keeps a %s chart as it is when it is a %s with addresses, no numbers and no workbook [cap:SH-55]',
    (host, kind) => {
      const data = { labels: ['a', 'b'], series: [{ name: 'S', values: [2, 1] }] },
        bare = chartIn[host]({ kind, data }).altered(
          inXml((text) => withoutCopies(text).replaceAll(/<cx:externalData\b.*?(?:\/>|<\/cx:externalData>)/gs, '')),
        )
      expect(JSON.stringify(bare.files().xml)).toContain('cx:f')
      expect(openChart(bare.files()).kind).toBe('kept')
    },
  )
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
