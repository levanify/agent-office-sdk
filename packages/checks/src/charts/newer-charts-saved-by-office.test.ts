import { bytesOfText, faultsOfFile, OfficePackage } from '@office/ooxml'
import { readDeck, writeDeck } from '@office/deck'
import { readDocument, writeDocument } from '@office/doc'
import { readWorkbook, writeWorkbook } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const kinds = ['funnel', 'treemap', 'sunburst'] as const,
  grouped = ['treemap', 'sunburst'] as const,
  now = '2026-12-24T10:00:00.000Z'
const table = (labels: readonly string[], values: readonly number[]): object => ({
  labels,
  series: [{ name: 'Sales', values }],
})
const goods = {
  labels: ['Shoes', 'Hats', 'Phones', 'Laptops'],
  outerLabels: [['Clothes', 'Clothes', 'Tech', 'Tech']],
  series: [{ name: 'Sales', values: [30, 10, 20, 40] }],
}
const longer = table(['z', 'a', 'b', 'c'], [40, 30, 20, 10])
const hosts = [
  [
    'deck',
    (kind: string) => {
      const work = chartIn.deck({ kind, data: table(['a', 'b', 'c'], [30, 20, 10]) })
      work.run('setChartData', { data: longer })
      return work
    },
    (bytes: Uint8Array) => writeDeck(readDeck(bytes).deck, { copy: 'clean' }).bytes,
  ],
  [
    'document',
    (kind: string) => {
      const work = chartIn.text({ kind, data: table(['a', 'b', 'c'], [30, 20, 10]) })
      work.run('setChartData', { data: longer })
      return work
    },
    (bytes: Uint8Array) => writeDocument(readDocument(bytes, 'Charts').doc, { copy: 'clean' }).bytes,
  ],
  [
    'sheet',
    (kind: string) => {
      const work = chartIn.sheet({ kind, data: { range: 'Sheet1!A1:B4' } })
      work.run('insertRows', { before: 'Sheet1!2:2', values: [['z', 40]] })
      work.run('setChartData', { data: { range: 'Sheet1!A1:B5' } })
      return work
    },
    (bytes: Uint8Array) =>
      writeWorkbook(readWorkbook(bytes, { title: 'Charts', zone: 'UTC' }).book, { copy: 'clean', now }).bytes,
  ],
] as const
const everywhere = hosts.flatMap(([host, make, clean]) => kinds.map((kind) => [kind, host, make, clean] as const))
const chartsIn = (bytes: Uint8Array): readonly string[] => {
  const pack = OfficePackage.open(bytes)
  return pack.paths
    .filter((p) => p.endsWith('.xml'))
    .map((p) => pack.text(p) ?? '')
    .filter((text) => /<cx?:chartSpace/.test(text))
}
const chartText = (work: ChartAtWork): string => chartsIn(work.file()).find((t) => t.includes('<cx:chartSpace')) ?? ''
const settings = (text: string): readonly string[] =>
  [...text.matchAll(/<cx:dataLabel idx.*?<\/cx:dataLabel>/gs)].map(
    ([label]) => /<a:bodyPr[^>]*>/.exec(label)?.[0] ?? '',
  )

describe('newer charts that Office saves and opens again', () => {
  it.each(everywhere)('H12 writes nothing of our own into a %s in a %s [cap:SH-55]', (kind, _, make, clean) => {
    const work = make(kind),
      rows = work.says().rows
    for (const bytes of [work.file(), clean(work.file())]) {
      const text = chartsIn(bytes).join('')
      expect(text).toContain('<cx:chartSpace')
      expect(text).not.toMatch(/\bao\b|cx:extLst/)
      expect(faultsOfFile(bytes)).toEqual([])
    }
    expect(work.again().says().rows).toEqual(rows)
  })
  it.each(kinds)('H04 still knows the rows of a %s when two people change it at the same time [cap:SH-55]', (kind) => {
    const work = chartIn.deck({ kind, data: table(['a', 'b', 'c'], [30, 20, 10]) })
    work.run('setChartData', { data: longer })
    work.run('setChartText', { labels: null })
    const colleague = work.twin(),
      { recorded } = work.run('setSeries', { series: 1, points: [{ point: 2, colour: '#00AA00' }] })
    colleague.run('setChartData', { data: table(['y', 'z', 'a', 'b', 'c'], [50, 40, 30, 20, 10]) })
    expect(colleague.also(recorded)).toBeUndefined()
    expect(chartText(colleague)).toContain('<cx:dataPt idx="2">')
  })
  it('H12 keeps our note in an ordinary chart [cap:SH-55]', () => {
    const work = chartIn.deck({ kind: 'pie', data: table(['a', 'b', 'c'], [30, 20, 10]) })
    work.run('setChartData', { data: longer })
    expect(chartsIn(work.file()).join('')).toContain('ao:memory')
  })
  it.each([
    ['below', 1],
    ['on', 0],
  ] as const)(
    'H09 finds a foreign name that is explained %s the extension of a newer chart [cap:SH-55]',
    (place, found) => {
      const work = chartIn.deck({ kind: 'funnel', data: table(['a', 'b'], [2, 1]) }),
        pack = work.pack(),
        path = pack.paths.find((p) => (pack.text(p) ?? '').includes('<cx:chartSpace')) ?? '',
        name = 'xmlns:me="https://example.com/notes"',
        note =
          place === 'below'
            ? `<cx:ext uri="{1}"><me:note ${name}/></cx:ext>`
            : `<cx:ext uri="{1}" ${name}><me:note/></cx:ext>`
      pack.setBytes(
        path,
        bytesOfText(
          (pack.text(path) ?? '').replace('</cx:chartSpace>', `<cx:extLst>${note}</cx:extLst></cx:chartSpace>`),
        ),
      )
      expect(faultsOfFile(pack.save()).filter((f) => f.place === 'cx:ext')).toHaveLength(found)
    },
  )
})

describe('labels of single blocks', () => {
  const coloured = (kind: string): ChartAtWork => {
    const work = chartIn.deck({ kind, data: goods })
    work.run('setChartStyle', { colours: ['#112233', '#FFE066'] })
    return work
  }
  it('H12 keeps the words of a treemap on one line, where Office puts them [cap:SH-55]', () => {
    const found = settings(chartText(coloured('treemap')))
    expect(found).toHaveLength(3)
    for (const one of found) expect(one).toMatch(/^<a:bodyPr wrap="none"\/?>$/)
  })
  it('H12 keeps the words of a sunburst on one line in the middle of their block [cap:SH-55]', () => {
    const found = settings(chartText(coloured('sunburst')))
    expect(found).toHaveLength(3)
    for (const one of found)
      for (const said of [
        'wrap="none"',
        'anchor="ctr"',
        'anchorCtr="1"',
        'lIns="0"',
        'tIns="0"',
        'rIns="0"',
        'bIns="0"',
      ])
        expect(one).toContain(said)
  })
  it.each(grouped)('H12 keeps the text settings that came with a label of a %s [cap:SH-55]', (kind) => {
    const own = '<a:bodyPr rot="600000" wrap="square"/>',
      work = coloured(kind).altered(
        inXml((text) => text.replaceAll(/(<cx:dataLabel idx.*?)<a:bodyPr[^>]*\/>/gs, `$1${own}`)),
      )
    work.run('setChartText', { title: 'Sales' })
    expect(settings(chartText(work))).toEqual([own, own, own])
  })
  it.each(grouped)('H12 still changes the letters of a %s with its colours after an upload [cap:SH-55]', (kind) => {
    const work = coloured(kind).again()
    work.run('setChartStyle', { colours: ['#112233', '#223311'] })
    expect(settings(chartText(work))).toEqual([])
  })
  it('H12 gives the words new settings when a treemap becomes a sunburst [cap:SH-55]', () => {
    const work = coloured('treemap').again()
    work.run('setSeries', { series: 1, kind: 'sunburst' })
    const found = settings(chartText(work))
    expect(found.length).toBeGreaterThan(0)
    for (const one of found) expect(one).toContain('anchor="ctr"')
  })
})
