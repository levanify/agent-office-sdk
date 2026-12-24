import { openSnapshot as openDeck, readDeck, snapshotFor as deckFor, writeDeck } from '@office/deck'
import { openSnapshot as openDocument, readDocument, snapshotFor as documentFor, writeDocument } from '@office/doc'
import { bytesOfText, faultsOfFile, OfficePackage } from '@office/ooxml'
import { readWorkbook, writeWorkbook } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const kinds = ['funnel', 'treemap', 'sunburst'] as const,
  now = '2026-12-24T10:00:00.000Z'
const sides = [
  {
    side: 'chartStyle',
    relation: 'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
    content: 'application/vnd.ms-office.chartstyle+xml',
  },
  {
    side: 'chartColorStyle',
    relation: 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
    content: 'application/vnd.ms-office.chartcolorstyle+xml',
  },
] as const
const space =
  'xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const uploaded = [
  `<cs:chartStyle ${space} id="77" secret="SECRET"/>`,
  `<cs:colorStyle ${space} meth="cycle" id="78"><a:schemeClr val="accent3"/></cs:colorStyle>`,
] as const
const table = { labels: ['a', 'b', 'c'], series: [{ name: 'A', values: [30, 20, 10] }] }
interface Host {
  readonly name: string
  readonly make: (kind: string) => ChartAtWork
  readonly second: object
  readonly copy: readonly [edit: string, input: object]
  readonly clean: (bytes: Uint8Array) => readonly Uint8Array[]
}
const hosts: readonly Host[] = [
  {
    name: 'deck',
    make: (kind) => chartIn.deck({ kind, data: table }),
    second: { on: 'Slide 1', data: table },
    copy: ['duplicateSlide', { slide: 'Slide 1' }],
    clean: (bytes) => {
      const { deck } = readDeck(bytes)
      return [
        writeDeck(deck, { copy: 'clean' }).bytes,
        writeDeck(openDeck(deckFor(deck, 'viewer')), { copy: 'full' }).bytes,
      ]
    },
  },
  {
    name: 'document',
    make: (kind) => chartIn.text({ kind, data: table }),
    second: { where: 'end', data: table },
    copy: ['copyChart', { chart: 'chart 1', where: 'end' }],
    clean: (bytes) => {
      const { doc } = readDocument(bytes, 'Charts')
      return [
        writeDocument(doc, { copy: 'clean' }).bytes,
        writeDocument(openDocument(documentFor(doc, 'viewer')), { copy: 'full' }).bytes,
      ]
    },
  },
  {
    name: 'sheet',
    make: (kind) => chartIn.sheet({ kind, data: { range: 'Sheet1!A1:B4' } }),
    second: { on: 'Sheet1!H30', data: { range: 'Sheet1!A1:B4' } },
    copy: ['copySheet', { sheet: 'Sheet1', position: 2 }],
    clean: (bytes) => {
      const { book } = readWorkbook(bytes, { title: 'Charts', zone: 'UTC' })
      return [writeWorkbook(book, { copy: 'clean', now }).bytes]
    },
  },
]
const chartsIn = (pack: OfficePackage): readonly string[] =>
  pack.paths.filter((path) => /\.drawingml\.chart\+xml$|\.chartex\+xml$/.test(pack.contentType(path) ?? ''))
const besideIn = (pack: OfficePackage, chart: string): readonly (string | undefined)[] =>
  sides.map(({ relation, content }) => {
    const found = pack.relations(chart).filter((r) => r.type === relation)
    expect(found.length, relation).toBeLessThan(2)
    for (const r of found) expect(pack.contentType(r.target)).toBe(content)
    return found[0]?.target
  })
const stylePartsIn = (pack: OfficePackage): readonly string[] =>
  pack.paths.filter((path) => sides.some((s) => s.content === pack.contentType(path)))
function opensInOffice(bytes: Uint8Array, count: number): void {
  const pack = OfficePackage.open(bytes),
    charts = chartsIn(pack),
    beside = charts.flatMap((chart) => besideIn(pack, chart))
  expect(charts).toHaveLength(count)
  expect(beside).not.toContain(undefined)
  expect(new Set(beside).size).toBe(count * 2)
  expect(stylePartsIn(pack)).toHaveLength(count * 2)
  expect(faultsOfFile(bytes)).toEqual([])
}
const withOwnParts = (work: ChartAtWork): ChartAtWork =>
  work.altered((pack, chart) => {
    for (const [i, { relation, content }] of sides.entries()) {
      const path = `${chart.slice(0, chart.lastIndexOf('/'))}/${i === 0 ? 'style' : 'colors'}9.xml`
      pack.setBytes(path, bytesOfText(uploaded[i] ?? ''), content)
      pack.relate(chart, relation, path)
    }
  })
const ownPartsIn = (work: ChartAtWork): readonly (string | undefined)[] => {
  const pack = work.pack()
  return besideIn(pack, chartsIn(pack)[0] ?? '').map((path) => (path === undefined ? undefined : pack.text(path)))
}

describe.each(hosts)(
  'what Office needs beside a funnel, treemap or sunburst in a $name',
  ({ make, second, copy, clean }) => {
    it.each(kinds)('H12 gives a new %s a style part and a colours part [cap:SH-55]', (kind) => {
      const work = make(kind)
      opensInOffice(work.file(), 1)
      opensInOffice(work.again().file(), 1)
    })
    it.each(kinds)('H12 gives two charts of the kind %s parts of their own [cap:SH-55]', (kind) => {
      const work = make(kind)
      work.run('addChart', { ...second, name: 'Chart 2', kind })
      opensInOffice(work.file(), 2)
    })
    it.each(kinds)(
      'H04 adds the parts when a pie becomes a %s, and leaves none behind on the way back [cap:SH-55]',
      (kind) => {
        const work = make('pie'),
          turned = work.run('setSeries', { series: 'all', kind })
        opensInOffice(work.file(), 1)
        const again = work.again()
        again.run('setSeries', { series: 'all', kind: 'pie' })
        expect(stylePartsIn(again.pack())).toEqual([])
        expect(faultsOfFile(again.file())).toEqual([])
        expect(turned.undo()).toBeUndefined()
        expect(stylePartsIn(work.pack())).toEqual([])
        expect(faultsOfFile(work.file())).toEqual([])
      },
    )
    it('H09 keeps the style and the colours of an uploaded chart through every kind [cap:SH-55]', () => {
      const work = withOwnParts(make('pie')),
        before = ownPartsIn(work)
      expect(before.map((text) => /id="(\d+)"/.exec(text ?? '')?.[1])).toEqual(['77', '78'])
      for (const kind of [...kinds, 'pie']) {
        work.run('setSeries', { series: 'all', kind })
        expect(ownPartsIn(work), kind).toEqual(before)
        expect(stylePartsIn(work.pack()), kind).toHaveLength(2)
      }
    })
    it.each(kinds)('H04 gives a copy with a %s parts of its own [cap:SH-55]', (kind) => {
      const work = make(kind).again()
      work.run(...copy)
      opensInOffice(work.file(), 2)
      opensInOffice(work.again().file(), 2)
    })
    it.each(kinds)('P11 keeps the parts of a %s in a copy for others [cap:SH-55]', (kind) => {
      for (const bytes of clean(make(kind).file())) opensInOffice(bytes, 1)
    })
  },
)

it.each(hosts.filter((h) => h.name !== 'sheet'))(
  'P11 keeps the colours of an uploaded funnel in a copy of a $name for others, and nothing that is not known [cap:SH-55]',
  ({ make, clean }) => {
    const own = withOwnParts(make('pie'))
    own.run('setSeries', { series: 'all', kind: 'funnel' })
    for (const bytes of clean(own.file())) {
      opensInOffice(bytes, 1)
      const pack = OfficePackage.open(bytes),
        text = stylePartsIn(pack)
          .map((path) => pack.text(path) ?? '')
          .join('')
      expect(text).toContain('id="77"')
      expect(text).toContain('<a:schemeClr val="accent3"/>')
      expect(text).not.toContain('SECRET')
    }
  },
)

describe('the file checker and newer charts', () => {
  const work = chartIn.sheet({ kind: 'funnel', data: { range: 'Sheet1!A1:B4' } })
  const faultsAfter = (change: (pack: OfficePackage, chart: string) => void): readonly string[] => {
    const pack = OfficePackage.open(work.file())
    change(pack, chartsIn(pack)[0] ?? '')
    return faultsOfFile(pack.save()).flatMap((f) => (f.part.includes('/chart') ? [f.place] : []))
  }
  it.each(sides)('F09 names a funnel without a $side part, which Office refuses [cap:SH-55]', ({ side, relation }) => {
    expect(
      faultsAfter((pack, chart) => {
        const gone = pack.relations(chart).filter((r) => r.type === relation)
        pack.setRelations(
          chart,
          pack.relations(chart).filter((r) => r.type !== relation),
        )
        for (const r of gone) pack.remove(r.target)
      }),
    ).toEqual([side])
  })
  it('F09 names a funnel whose series says its axis, which Office refuses [cap:SH-55]', () => {
    expect(
      faultsAfter((pack, chart) => {
        pack.setBytes(
          chart,
          bytesOfText((pack.text(chart) ?? '').replace('</cx:series>', '<cx:axisId>1</cx:axisId></cx:series>')),
        )
      }),
    ).toEqual(['cx:axisId'])
  })
  it.each(kinds)('H12 lets the letters on the blocks of a %s be light [cap:SH-55]', (kind) => {
    const pack = chartIn.deck({ kind, data: table }).pack(),
      style = pack.text(pack.paths.find((p) => /chartStyle[^/]*\.xml$/.test(p)) ?? '') ?? '',
      entry = /<cs:dataLabel>.*?<\/cs:dataLabel>/s.exec(style)?.[0]
    expect(entry).toMatch(/<cs:fontRef[^>]*><a:schemeClr val="lt1"\/><\/cs:fontRef>/)
  })
})
