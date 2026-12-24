import { drawChart, faultsIn, loadFonts, plainTheme, type FontBook } from '@office/draw'
import { readXml, writeXml } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { chartIn, inXml, type Alter, type ChartAtWork } from './uploaded-chart.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const kinds = ['treemap', 'sunburst'] as const
type Row = readonly (string | number)[]
const goods: readonly Row[] = [
  ['Clothes', 'Shoes', 30],
  ['Clothes', 'Hats', 10],
  ['Tech', 'Phones', 20],
  ['Tech', 'Laptops', 40],
]
const three: readonly Row[] = [
  ['Tech', 'Phones', 'Old', 10],
  ['Clothes', 'Shoes', 'Red', 20],
  ['Tech', 'Laptops', 'Big', 30],
  ['Clothes', 'Hats', 'Wool', 40],
  ['Tech', 'Phones', 'New', 50],
]
const table = (rows: readonly Row[]): object => {
  const names = rows.map((row) => row.slice(0, -1).map(String)),
    depth = names[0]?.length ?? 0
  return {
    labels: names.map((n) => n.at(-1) ?? ''),
    outerLabels: Array.from({ length: depth - 1 }, (_, i) => names.map((n) => n[depth - 2 - i] ?? '')),
    series: [{ name: 'Sales', values: rows.map((row) => row.at(-1)) }],
  }
}
const cells = (rows: readonly Row[]): readonly (readonly (string | number)[])[] => [['Group', 'Item', 'Sales'], ...rows]
const onSheet = (kind: string, rows = goods): ChartAtWork => {
  const work = chartIn.sheet({ kind, data: { range: 'Sheet1!A1:B4' } })
  work.run('setCells', { at: 'Sheet1!A10', values: cells(rows) })
  work.run('setChartData', { data: { range: `Sheet1!A10:C${10 + rows.length}`, seriesIn: 'columns' } })
  return work
}
const hosts = [
  ['deck', (kind: string, rows = goods) => chartIn.deck({ kind, data: table(rows) })],
  ['document', (kind: string, rows = goods) => chartIn.text({ kind, data: table(rows) })],
  ['sheet', onSheet],
] as const
const everywhere = hosts.flatMap(([host, make]) => kinds.map((kind) => [kind, host, make] as const))
const chartText = (work: ChartAtWork): string => {
  const pack = work.pack()
  return pack.text(pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) ?? '') ?? ''
}
const colours = (text: string): Readonly<Record<string, string>> =>
  Object.fromEntries<string>(
    [...text.matchAll(/<cx:dataPt idx="(\d+)">(.*?)<\/cx:dataPt>/gs)].map(([, idx, inside = '']) => [
      idx ?? '',
      /srgbClr val="(\w+)"/.exec(inside)?.[1] ?? '',
    ]),
  )
const labelled = (text: string, name: string): readonly string[] =>
  [...text.matchAll(new RegExp(`<cx:${name} idx="(\\d+)"`, 'g'))].map(([, idx = '']) => idx)
const point = (idx: number, colour: string): string =>
  `<cx:dataPt idx="${idx}"><cx:spPr><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill></cx:spPr></cx:dataPt>`
const label = (idx: number): string =>
  `<cx:dataLabel idx="${idx}"><cx:visibility seriesName="0" categoryName="1" value="1"/><cx:separator>; </cx:separator></cx:dataLabel>`
const labels = (inside: string): string =>
  `<cx:dataLabels><cx:visibility seriesName="0" categoryName="1" value="0"/>${inside}</cx:dataLabels>`
const marked = (points: string, inside = ''): Alter =>
  inXml((text) =>
    text
      .replaceAll(/<cx:dataPt\b.*?<\/cx:dataPt>/gs, '')
      .replace(/<cx:dataLabels\b.*?<\/cx:dataLabels>/s, '')
      .replace('<cx:dataId', `${points}${labels(inside)}<cx:dataId`),
  )
const clothesAndPhones = marked(
  `${point(0, 'AA0000')}${point(4, '00AA00')}`,
  `${label(0)}<cx:dataLabelHidden idx="4"/>`,
)
const withoutCopies = inXml((text) => text.replaceAll(/<cx:lvl\b[^>]*>.*?<\/cx:lvl>/gs, ''))
const withoutLabels = inXml((text) => text.replace(/<cx:dataLabels\b.*?<\/cx:dataLabels>/s, ''))
const phones: Row = ['Tech', 'Phones', 20],
  laptops: Row = ['Tech', 'Laptops', 40],
  hats: Row = ['Clothes', 'Hats', 10],
  shoes: Row = ['Clothes', 'Shoes', 30]

describe('the numbers that Office gives to the blocks of a chart', () => {
  it.each(everywhere)('H12 colours the right row of a %s in a %s [cap:SH-55]', (kind, _, make) => {
    const work = make(kind)
    work.run('setSeries', {
      series: 1,
      points: [
        { point: 2, colour: '#0000AA' },
        { point: 3, colour: '#00AA00' },
      ],
    })
    expect(colours(chartText(work))).toEqual({ 2: '0000AA', 4: '00AA00' })
    const again = work.again()
    again.run('setChartText', { title: 'Sales' })
    expect(colours(chartText(again))).toEqual({ 2: '0000AA', 4: '00AA00' })
  })
  it.each(kinds)('H12 starts a group again when its name comes back further down a %s [cap:SH-55]', (kind) => {
    const work = chartIn.deck({ kind, data: table(three) })
    work.run('setSeries', {
      series: 1,
      points: [1, 2, 3, 4, 5].map((n) => ({ point: n, colour: `#00000${n}` })),
    })
    expect(colours(chartText(work))).toEqual({ 2: '000001', 5: '000002', 8: '000003', 11: '000004', 14: '000005' })
  })
  it('H12 keeps row numbers in a funnel [cap:SH-55]', () => {
    const work = chartIn.deck({ kind: 'funnel', data: table(goods) })
    work.run('setSeries', { series: 1, points: [{ point: 3, colour: '#00AA00' }] })
    expect(colours(chartText(work))).toEqual({ 2: '00AA00' })
  })
  it.each(everywhere)('H12 gives a group the colour of its branch in a %s in a %s [cap:SH-55]', (kind, _, make) => {
    const work = make(kind)
    work.run('setChartStyle', { colours: ['#112233', '#445566'] })
    expect(colours(chartText(work))).toEqual({
      0: '112233',
      1: '112233',
      2: '112233',
      3: '445566',
      4: '445566',
      5: '445566',
    })
  })
  it('H12 gives the name of a light group dark letters, as its rows have [cap:SH-55]', () => {
    const work = chartIn.deck({ kind: 'sunburst', data: table(goods) })
    work.run('setChartStyle', { colours: ['#112233', '#FFFF99'] })
    expect(labelled(chartText(work), 'dataLabel')).toEqual(['3', '4', '5'])
    work.run('setChartStyle', { colours: ['#FFFF99', '#112233'] })
    expect(labelled(chartText(work), 'dataLabel')).toEqual(['0', '1', '2'])
  })
  it('H14 draws the inner ring in the colour of the group, not of its first row [cap:SH-55]', () => {
    const work = chartIn
        .deck({ kind: 'sunburst', data: table(goods) })
        .altered(marked(`${point(0, 'AA0000')}${point(1, '00AA00')}`)),
      { instructions } = drawChart(work.chart(), { x: 0, y: 0, width: 480, height: 300 }, fonts, plainTheme()),
      text = JSON.stringify(instructions).toUpperCase()
    expect(text.split('#AA0000').length - 1).toBe(1)
    expect(text.split('#00AA00').length - 1).toBe(1)
  })
  it.each(kinds)('H09 knows which numbers belong to no block of a %s [cap:SH-55]', (kind) => {
    const start = chartIn.deck({ kind, data: table(goods) }),
      faults = (idx: number): readonly string[] => {
        const files = start.files(),
          text = writeXml(files.xml).replace('<cx:dataLabels', `${point(idx, 'AA0000')}<cx:dataLabels`)
        return faultsIn({ ...files, xml: readXml(text) }, true)
      }
    expect(faults(5)).toEqual([])
    expect(faults(6)).toContain('A style belongs to a point that is gone')
  })
})

describe('marks on the groups and rows of an uploaded chart', () => {
  const steps: readonly (readonly [string, readonly Row[], object, readonly string[], readonly string[]])[] = [
    [
      'a row was added to its group',
      [shoes, ['Clothes', 'Socks', 5], hats, phones, laptops],
      { 0: 'AA0000', 5: '00AA00' },
      ['0'],
      ['5'],
    ],
    ['its first row was deleted', [hats, phones, laptops], { 0: 'AA0000', 3: '00AA00' }, ['0'], ['3']],
    ['the groups changed places', [phones, laptops, shoes, hats], { 1: '00AA00', 3: 'AA0000' }, ['3'], ['1']],
    ['the group was deleted', [phones, laptops], { 1: '00AA00' }, [], ['1']],
  ]
  it.each(
    steps.flatMap((step) =>
      kinds.flatMap((kind) => (['deck', 'text'] as const).map((host) => [step[0], kind, host, step] as const)),
    ),
  )('H12 follows its block when %s in a %s in a %s [cap:SH-55]', (_, kind, host, [, rows, wanted, shown, hidden]) => {
    const work = chartIn[host]({ kind, data: table(goods) }).altered(clothesAndPhones)
    work.run('setChartData', { data: table(rows) })
    const text = chartText(work)
    expect(colours(text)).toEqual(wanted)
    expect(labelled(text, 'dataLabel')).toEqual(shown)
    expect(labelled(text, 'dataLabelHidden')).toEqual(hidden)
  })
  it.each(everywhere)(
    'H12 keeps every mark in place when a title is added to a %s in a %s, and on undo [cap:SH-55]',
    (kind, _, make) => {
      const work = make(kind).altered(clothesAndPhones),
        { undo } = work.run('setChartText', { title: 'Sales' })
      expect(colours(chartText(work))).toEqual({ 0: 'AA0000', 4: '00AA00' })
      expect(undo()).toBeUndefined()
      expect(colours(chartText(work))).toEqual({ 0: 'AA0000', 4: '00AA00' })
      expect(labelled(chartText(work), 'dataLabel')).toEqual(['0'])
    },
  )
  it.each(kinds)('H12 gives a group its mark back when its rows return to a %s [cap:SH-55]', (kind) => {
    const work = chartIn.deck({ kind, data: table(goods) }).altered(clothesAndPhones),
      { undo } = work.run('setChartData', { data: table([phones, laptops]) })
    expect(undo()).toBeUndefined()
    expect(colours(chartText(work))).toEqual({ 0: 'AA0000', 4: '00AA00' })
  })
  it.each(kinds)(
    'H12 puts a new colour on its own row of a %s after a colleague added a row above it [cap:SH-55]',
    (kind) => {
      const start = chartIn
          .deck({ kind, data: table(goods) })
          .altered(marked(point(3, 'AA0000')))
          .altered(withoutLabels),
        colleague = start.twin(),
        { recorded } = start.run('setSeries', { series: 1, points: [{ point: 3, colour: '#00AA00' }] })
      colleague.run('setChartData', { data: table([['Clothes', 'Socks', 5], ...goods]) })
      expect(colleague.also(recorded)).toBeUndefined()
      expect(colours(chartText(colleague))).toEqual({ 4: 'AA0000', 5: '00AA00' })
    },
  )
  it.each(kinds.flatMap((kind) => [[kind, 'with'] as const, [kind, 'without'] as const]))(
    'H12 follows the rows of a sheet in a %s that came %s a copy of its cells [cap:SH-55]',
    (kind, copies) => {
      const first = onSheet(kind).altered(clothesAndPhones),
        work = copies === 'with' ? first : first.altered(withoutCopies)
      expect(colours(chartText(work))).toEqual({ 0: 'AA0000', 4: '00AA00' })
      expect(labelled(chartText(work), 'dataLabel')).toEqual(['0'])
      const { undo } = work.run('insertRows', { before: 'Sheet1!12:12', values: [['Clothes', 'Socks', 5]] })
      expect(colours(chartText(work))).toEqual({ 0: 'AA0000', 5: '00AA00' })
      expect(undo()).toBeUndefined()
      work.run('sort', { range: 'Sheet1!A10:C14', by: [{ column: 'Group', descending: true }] })
      expect(colours(chartText(work))).toEqual({ 3: 'AA0000', 4: '00AA00' })
    },
  )
  it.each(kinds)('H12 keeps the mark of a group in a %s when a cell gives the group a new name [cap:SH-55]', (kind) => {
    const work = onSheet(kind).altered(clothesAndPhones)
    work.run('setCells', { at: 'Sheet1!A11', values: [['Garments'], ['Garments']] })
    expect(colours(chartText(work))).toEqual({ 0: 'AA0000', 4: '00AA00' })
    work.run('setCells', { at: 'Sheet1!A11', values: [['Tech'], ['Tech']] })
    expect(colours(chartText(work))).toEqual({ 3: '00AA00' })
  })
})
