import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { isRefusal, OpenArtifact, type RawEdit } from '@office/core'
import {
  BlockId,
  doc,
  documentPages,
  pages,
  readDocument,
  type Doc,
  type DocReader,
  type DocumentPages,
} from '@office/doc'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { bytesOfText, OfficePackage } from '@office/ooxml'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  words = 'The quick brown fox jumps over the lazy dog and runs on to the river. '
const flat = (all: readonly Instruction[]): readonly Instruction[] =>
  all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const p = (text: string, look = ''): string =>
    `<w:p><w:pPr>${look}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`,
  line = '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/>'
const many = (count: number, name: string, look = line): string =>
  Array.from({ length: count }, (_, i) => p(`${name} ${i + 1}`, look)).join('')
const cell = (inside: string, look = ''): string =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${look}</w:tcPr>${p(inside, line)}</w:tc>`,
  table = (rows: string): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`
describe('a document in pages', () => {
  let fonts: FontBook
  beforeAll(async () => {
    fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  })
  const read = (body: string): Doc => readDocument(documentWith(body), 'Pages').doc
  const lines = (all: DocumentPages): readonly string[] =>
    Array.from({ length: all.count }, (_, i) =>
      flat(all.page(i)?.instructions ?? [])
        .flatMap((x) => (x.kind === 'glyphs' ? [x.text] : []))
        .join(' '),
    )
  const drawn = (body: string): readonly string[] => lines(documentPages(read(body), fonts))
  const edited = (...edits: readonly RawEdit[]): OpenArtifact<DocReader, Doc> => {
    const file = new OpenArtifact<DocReader, Doc>(doc, doc.empty('Pages'))
    did(file, edits, contextFrom('p'))
    return file
  }

  it('W04 fills a page with as many lines as it holds, and goes on with the next one', () => {
    const all = drawn(many(40, 'Line'))
    expect([
      all.length,
      all[0]?.includes('Line 29'),
      all[0]?.includes('Line 30'),
      all[1]?.startsWith('Line 30'),
    ]).toEqual([2, true, false, true])
  })
  it('W04 keeps a heading with the paragraph under it, and lines that belong together on one page', () => {
    const last = p('Heading', `<w:keepNext/>${line}`) + p('Under it', line),
      long = p(words.repeat(6), `<w:keepLines/>${line}`)
    expect(drawn(many(28, 'Line') + last).map((t) => t.includes('Heading'))).toEqual([false, true])
    expect(drawn(many(27, 'Line') + long).map((t) => t.includes('fox'))).toEqual([false, true])
  })
  it('W04 never leaves one line of a paragraph alone at the end or the start of a page', () => {
    const pagesOf = (before: number, look: string): readonly number[] => {
      const d = documentPages(read(many(before, 'Line') + p(words.repeat(6), look + line)), fonts)
      return Array.from(
        { length: d.count },
        (_, i) =>
          new Set(
            flat(d.page(i)?.instructions ?? []).flatMap((x) =>
              x.kind === 'glyphs' && !x.text.startsWith('Line') && x.text.trim() !== ''
                ? [Math.round(x.glyphs[0]?.y ?? 0)]
                : [],
            ),
          ).size,
      )
    }
    const whole = pagesOf(0, '')[0] ?? 0
    expect(whole).toBeGreaterThan(3)
    expect(pagesOf(28, '<w:widowControl/>')[0]).toBe(0)
    expect(pagesOf(28, '<w:widowControl w:val="0"/>')[0]).toBe(1)
    expect(pagesOf(30 - whole, '<w:widowControl/>')[1]).toBe(2)
  })
  it('W04 starts a new page where the text says so', () => {
    expect(
      drawn(`${p('One')}<w:p><w:r><w:br w:type="page"/></w:r></w:p>${p('Two')}${p('Three', '<w:pageBreakBefore/>')}`),
    ).toEqual(['One', 'Two', 'Three'])
  })
  it('W03 repeats the heading row on every page that the table goes over, and never splits a row that must stay whole', () => {
    const rows = Array.from(
        { length: 40 },
        (_, i) => `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(`Row ${i + 1}`)}${cell('x')}</w:tr>`,
      ).join(''),
      all = drawn(table(`<w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('Name')}${cell('Amount')}</w:tr>${rows}`))
    expect([all.length, ...all.map((t) => t.startsWith('Name Amount'))]).toEqual([2, true, true])
  })
  it('W03 draws a cell that goes over several rows once, beside all of them', () => {
    const [only = ''] = drawn(
      table(
        `<w:tr>${cell('Tall', '<w:vMerge w:val="restart"/>')}${cell('One')}</w:tr><w:tr>${cell('', '<w:vMerge/>')}${cell('Two')}</w:tr>`,
      ) + p('After'),
    )
    expect([only.split('Tall').length, only.includes('One'), only.includes('Two')]).toEqual([2, true, true])
  })
  it('W04 gives no height to an empty paragraph whose end is hidden, as between two tables, and keeps the last one', () => {
    const hidden = '<w:p><w:pPr><w:spacing w:before="200" w:after="200"/><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>',
      row = (name: string): string => table(`<w:tr>${cell(name)}</w:tr>`)
    const between = (body: string): number => {
      const drawnText = flat(documentPages(read(body), fonts).page(0)?.instructions ?? []),
        y = (name: string): number =>
          drawnText.flatMap((x) => (x.kind === 'glyphs' && x.text.includes(name) ? [x.glyphs[0]?.y ?? 0] : []))[0] ?? 0
      return y('Below') - y('Over')
    }
    expect(between(`${row('Over')}${hidden}${row('Below')}`)).toBeCloseTo(between(`${row('Over')}${row('Below')}`), 3)
    expect(between(`${p('Over', line)}${hidden}${p('Below', line)}`)).toBeCloseTo(24, 3)
    expect(drawn(`${p('Over', line)}${hidden}`)).toHaveLength(1)
  })
  it('W05 numbers the pages, and gives the first page its own footer', () => {
    const file = edited(
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [{ paragraph: 'First' }, { paragraph: 'Second' }, { paragraph: 'Third' }],
      },
      { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'page' },
      {
        edit: 'setHeaderFooter',
        kind: 'footer',
        content: [{ paragraph: [{ text: 'Page ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] }],
      },
      { edit: 'setHeaderFooter', kind: 'footer', pages: 'first', content: [{ paragraph: 'Cover' }] },
    )
    const all = lines(documentPages(file.reader, fonts)).map((t) => t.replace(/\s+/g, ' '))
    expect([
      all.length,
      all[0]?.includes('Cover'),
      all[0]?.includes('Page 1'),
      all[1]?.includes('Page 2 of 2'),
    ]).toEqual([2, true, false, true])
  })
  it('W05 gives each section its own paper, its own number look and its own start, and odd and even pages their own header', () => {
    const file = edited(
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [{ paragraph: 'Front' }, { paragraph: 'Body' }, { paragraph: 'More' }],
      },
      { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
      { edit: 'insertBreak', where: { before: 'paragraph 3' }, kind: 'page' },
      { edit: 'setSection', section: 'section 2', direction: 'landscape' },
      { edit: 'setPageNumbers', section: 'section 1', look: 'i', start: 3 },
      { edit: 'setPageNumbers', section: 'section 2', start: 1 },
      { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: [{ text: 'Odd ' }, { field: 'page' }] }] },
      {
        edit: 'setHeaderFooter',
        kind: 'header',
        pages: 'even',
        content: [{ paragraph: [{ text: 'Even ' }, { field: 'page' }] }],
      },
    )
    const all = documentPages(file.reader, fonts),
      said = lines(all).map((t) => t.replace(/\s+/g, ' ')),
      wide = Array.from({ length: all.count }, (_, i) => (all.page(i)?.width ?? 0) > (all.page(i)?.height ?? 0))
    expect([said.map((t) => /(Odd|Even) \w+/.exec(t)?.[0]), wide]).toEqual([
      ['Odd iii', undefined, 'Odd 1', 'Even 2'],
      [false, true, true, true],
    ])
  })
  it('W05 leaves an empty page before a section that starts at an odd number only after another odd page [cap:DO-24]', () => {
    const headers = (start: number): readonly (string | undefined)[] => {
      const file = edited(
        { edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Front' }, { paragraph: 'Body' }] },
        { edit: 'insertBreak', where: { before: 'paragraph 2' }, kind: 'section' },
        { edit: 'setPageNumbers', section: 'section 1', look: 'i', start },
        { edit: 'setPageNumbers', section: 'section 2', start: 1 },
        { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: [{ text: 'Odd ' }, { field: 'page' }] }] },
        {
          edit: 'setHeaderFooter',
          kind: 'header',
          pages: 'even',
          content: [{ paragraph: [{ text: 'Even ' }, { field: 'page' }] }],
        },
      )
      return lines(documentPages(file.reader, fonts)).map(
        (text) => /(Odd|Even) \w+/.exec(text.replace(/\s+/g, ' '))?.[0],
      )
    }
    expect(headers(3)).toEqual(['Odd iii', undefined, 'Odd 1'])
    expect(headers(4)).toEqual(['Even iv', 'Odd 1'])
  })
  it('H12 draws a chart with the numbers saved in it, and says so when it cannot draw a kind', () => {
    const space =
        'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
      points = (values: readonly string[]): string =>
        `<c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`
    const series = `<c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>S!A1:A2</c:f><c:strCache>${points(['North', 'South'])}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>S!B1:B2</c:f><c:numCache>${points(['3', '-1'])}</c:numCache></c:numRef></c:val></c:ser>`
    const axes =
        '<c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>',
      ends = '<c:axId val="1"/><c:axId val="2"/>'
    const chart = (plot: string): DocumentPages => {
      const pack = OfficePackage.open(
          documentWith(
            `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="3600000" cy="2400000"/><wp:docPr id="1" name="Chart"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="CHART"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
          ),
        ),
        main = 'word/document.xml'
      pack.setBytes(
        'word/charts/chart1.xml',
        bytesOfText(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${space}><c:chart><c:plotArea><c:layout/>${plot}${axes}</c:plotArea></c:chart></c:chartSpace>`,
        ),
        'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
      )
      const id = pack.relate(
        main,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
        'word/charts/chart1.xml',
      )
      pack.setBytes(main, bytesOfText((pack.text(main) ?? '').replace('CHART', id)))
      return documentPages(readDocument(pack.save(), 'x').doc, fonts)
    }
    const bars = chart(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series}${ends}</c:barChart>`),
      surface = chart(`<c:surfaceChart>${series}${ends}</c:surfaceChart>`)
    expect([lines(bars)[0]?.includes('North'), lines(bars)[0]?.includes('South'), bars.page(0)?.notExact]).toEqual([
      true,
      true,
      [],
    ])
    expect(surface.page(0)?.notExact.length).toBe(1)
  })
  it('W04 puts a footnote at the bottom of the page that names it, and moves lines to make room', () => {
    const file = edited(
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [{ paragraph: 'Margins widened.' }, { paragraph: 'Nothing else.' }],
      },
      { edit: 'addFootnote', at: 'paragraph 1', behind: 'widened', text: 'Before one-off items' },
    )
    const page = documentPages(file.reader, fonts).page(0),
      y = (text: string): number =>
        flat(page?.instructions ?? []).flatMap((x) =>
          x.kind === 'glyphs' && x.text.includes(text) ? [x.glyphs[0]?.y ?? 0] : [],
        )[0] ?? 0
    expect(y('Before')).toBeGreaterThan(y('Nothing') + 300)
  })
  it('W08 finds the letter at a point, and the caret for that letter at the same point', () => {
    const file = read(`${p(words.repeat(3))}${table(`<w:tr>${cell('Left')}${cell('Right')}</w:tr>`)}${p('End')}`),
      all = documentPages(file, fonts)
    for (const [place, offset] of [
      ['paragraph 1', 0],
      ['paragraph 1', 100],
      ['table 1 B1 paragraph 1', 3],
      ['paragraph 2', 3],
    ] as const) {
      const block = Schema.decodeUnknownSync(BlockId)(file.anchorFor(place)),
        caret = all.caretAt({ block, offset })
      expect(caret === undefined ? undefined : all.placeAt(caret.page, caret.x, caret.top + caret.height / 2)).toEqual({
        block,
        offset,
      })
    }
  })
  it('W08 lays out again only what an edit changed', () => {
    const blocks = Array.from({ length: 400 }, (_, i) => ({ paragraph: `${i + 1}. ${words.repeat(3)}` })),
      file = edited({ edit: 'insertBlocks', where: 'start', blocks }),
      first = documentPages(file.reader, fonts),
      before = Array.from({ length: first.count }, (_, i) => first.page(i))
    did(file, [{ edit: 'replaceText', find: '200. The', replacement: '200. One' }], contextFrom('q'))
    const next = documentPages(file.reader, fonts, first),
      same = before.filter((page, i) => next.page(i) === page).length
    expect([first.count > 20, next.count, same]).toEqual([true, first.count, first.count - 1])
  })
  it('W04 names what it cannot draw exactly, and gives one page for one place', () => {
    const file = read(
        `${p('One')}${p('Two', '<w:pageBreakBefore/>')}<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>`,
      ),
      all = documentPages(file, fonts),
      one = pages(file, 'paragraph 2', all)
    expect(all.page(1)?.notExact).toEqual(['An equation is drawn as a line of plain text'])
    expect(isRefusal(one) ? one : [one.count, one.page(0)?.title]).toEqual([1, 'Page 2'])
  })
})
