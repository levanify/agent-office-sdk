import { openSnapshot as openDeck, readDeck, snapshotFor as deckFor, writeDeck } from '@office/deck'
import { openSnapshot as openDocument, readDocument, snapshotFor as documentFor, writeDocument } from '@office/doc'
import { bytesOfText, faultsOfFile, OfficePackage } from '@office/ooxml'
import { readWorkbook, writeWorkbook } from '@office/sheet'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const table = { labels: ['a', 'b', 'c'], series: [{ name: 'A', values: [30, 20, 10] }] },
  range = { range: 'Sheet1!A1:B4' }
const hosts = {
  deck: {
    make: (kind: string) => chartIn.deck({ kind, data: table }),
    copies: (bytes: Uint8Array) => {
      const { deck } = readDeck(bytes)
      return [
        writeDeck(deck, { copy: 'clean' }).bytes,
        writeDeck(openDeck(deckFor(deck, 'commenter')), { copy: 'full' }).bytes,
        writeDeck(openDeck(deckFor(deck, 'viewer')), { copy: 'full' }).bytes,
      ]
    },
  },
  document: {
    make: (kind: string) => chartIn.text({ kind, data: table }),
    copies: (bytes: Uint8Array) => {
      const { doc } = readDocument(bytes, 'Charts')
      return [
        writeDocument(doc, { copy: 'clean' }).bytes,
        writeDocument(openDocument(documentFor(doc, 'commenter')), { copy: 'full' }).bytes,
        writeDocument(openDocument(documentFor(doc, 'viewer')), { copy: 'full' }).bytes,
      ]
    },
  },
  sheet: {
    make: (kind: string) => chartIn.sheet({ kind, data: range }),
    copies: (bytes: Uint8Array) => {
      const { book } = readWorkbook(bytes, { title: 'Charts', zone: 'UTC' })
      return [writeWorkbook(book, { copy: 'clean', now: '2026-12-24T10:00:00.000Z' }).bytes]
    },
  },
}
const spaces =
    'xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:own="urn:own-SECRET"',
  hidden =
    '<!--SECRET comment--><?own SECRET instruction?><own:note own:by="SECRET">SECRET element</own:note><cs:extLst><a:ext uri="{SECRET}"><own:more>SECRET extension</own:more></a:ext></cs:extLst>',
  sides = [
    [
      'chartStyle',
      `<cs:chartStyle ${spaces} id="77" own:by="SECRET"><cs:title><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="accent4"/>${hidden}</cs:fontRef></cs:title>${hidden}</cs:chartStyle>`,
    ],
    [
      'chartColorStyle',
      `<cs:colorStyle ${spaces} meth="cycle" id="78" own:by="SECRET"><a:schemeClr val="accent3">${hidden}</a:schemeClr>${hidden}</cs:colorStyle>`,
    ],
  ] as const
const kinds = ['column', 'funnel'] as const
function copiesOf(kind: string, host: keyof typeof hosts): readonly string[] {
  const { make, copies } = hosts[host],
    uploaded = make(kind).altered((pack, chart) => {
      for (const [side, text] of sides) {
        const type = `http://schemas.microsoft.com/office/2011/relationships/${side}`,
          held = pack.relations(chart).find((r) => r.type === type)?.target,
          path = held ?? `${chart.slice(0, chart.lastIndexOf('/'))}/${side}9.xml`
        pack.setBytes(path, bytesOfText(text), `application/vnd.ms-office.${side.toLowerCase()}+xml`)
        if (held === undefined) pack.relate(chart, type, path)
      }
    })
  return copies(uploaded.file()).map((bytes) => {
    const pack = OfficePackage.open(bytes)
    expect(faultsOfFile(bytes)).toEqual([])
    return pack.paths.map((p) => (/\.(xml|rels)$/.test(p) ? (pack.text(p) ?? '') : '')).join('')
  })
}

it.each((['deck', 'document'] as const).flatMap((host) => kinds.map((kind) => [kind, host] as const)))(
  'P11 keeps the looks of a %s in a copy of a %s for others, and no comment, foreign element or extension beside them [cap:SH-55]',
  (kind, host) => {
    for (const text of copiesOf(kind, host)) {
      expect(text).not.toContain('SECRET')
      expect(text).toMatch(/<cs:chartStyle [^>]*id="77".*<a:schemeClr val="accent4"\/>/s)
      expect(text).toMatch(/<cs:colorStyle [^>]*id="78".*<a:schemeClr val="accent3"\/>/s)
    }
  },
)
it.each(kinds)(
  'P11 lets no comment, foreign element or extension beside the looks of a %s into a clean workbook [cap:SH-55]',
  (kind) => {
    for (const text of copiesOf(kind, 'sheet')) expect(text).not.toContain('SECRET')
  },
)
