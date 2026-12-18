import { readFile } from 'node:fs/promises'
import { OpenArtifact } from '@office/core'
import { doc, documentPages, layOutInSteps, readDocument, saveSnapshot, type BlockId, type BlockPlace, type Doc, type DocReader, type DocumentPages } from '@office/doc'
import { loadFonts, type FontBook } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, sampleDocument } from './sample-document.ts'
import { runPages, whatDiffers } from './same-pages.ts'
import { documentWith, trackedDocument } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), words = 'The quick brown fox jumps over the lazy dog and runs on to the river. ', exact = '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/>'
const p = (text: string, look = exact): string => `<w:p><w:pPr>${look}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`, many = (count: number, name = 'Line'): string => Array.from({ length: count }, (_, i) => p(`${name} ${i + 1}.`)).join('')
const cell = (...texts: readonly string[]): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${texts.map((t) => p(t)).join('')}</w:tc>`, row = (cells: string, look = ''): string => `<w:tr>${look}${cells}</w:tr>`
const table = (rows: string): string => `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`
interface Opened { readonly file: OpenArtifact<DocReader, Doc>; readonly all: DocumentPages; readonly block: (start: string) => BlockId; readonly text: (place: BlockPlace | undefined) => string }

describe('writing in a document in pages', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const opened = (start: Uint8Array): Opened => {
    const file = new OpenArtifact<DocReader, Doc>(doc, start), all = documentPages(file.reader, fonts), textOf = (id: BlockId): string => { const e = file.reader.find(id); return e === undefined ? '' : file.reader.inline(e).text }
    const ids = [...new Set(Array.from({ length: all.count }, (_, i) => all.linesOn(i).map((l) => l.block)).flat())]
    return { file, all, text: (place) => (place === undefined ? 'nowhere' : textOf(place.block)), block: (words_) => { const id = ids.find((one) => textOf(one).startsWith(words_)); if (id === undefined) throw new Error('No such paragraph'); return id } }
  }
  const made = (body: string): Opened => opened(saveSnapshot(readDocument(documentWith(body), 'Writing').doc))

  it('W04 gives after each random edit, and while typing, the very pages that a new layout gives, and never calls an old page up to date', () => {
    const starts = [sampleDocument(), trackedDocument(), saveSnapshot(readDocument(documentWith(many(70) + table(Array.from({ length: 30 }, (_, i) => row(cell(`Row ${i + 1}`, words) + cell('x'))).join('')) + p(words.repeat(40)) + many(20, 'End')), 'Long').doc)]
    let edits = 0, typed = 0
    for (let seed = 1; seed <= 24; seed++) {
      const ran = runPages(seed, 10, starts[seed % 3] ?? sampleDocument(), fonts)
      expect(ran.wrong, `chain ${seed}`).toBeUndefined()
      edits += ran.edits
      typed += ran.typed
    }
    expect([edits > 150, typed > 80]).toEqual([true, true])
  }, 120_000)
  it('W04 lays out page by page, says which pages are up to date, and shows the earlier ones until then', () => {
    const { file, all, block } = made(many(200))
    did(file, [{ edit: 'setText', at: block('Line 1.'), text: 'Changed' }], contextFrom('w'))
    const now = layOutInSteps(file.reader, fonts, all), before = JSON.stringify(all.page(4))
    expect([now.done, now.count, now.isCurrent(0)]).toEqual([false, all.count, false])
    expect([now.go(() => true), now.isCurrent(0), now.isCurrent(1), JSON.stringify(now.page(4)) === before]).toEqual([false, true, false, true])
    expect([now.go(), now.isCurrent(4), whatDiffers(now, documentPages(file.reader, fonts))]).toEqual([true, true, undefined])
  })
  it('W04 does not call a page up to date while the number of pages on it is not known', () => {
    const file = opened(saveSnapshot(readDocument(documentWith(many(80)), 'x').doc)).file
    did(file, [{ edit: 'setHeaderFooter', kind: 'footer', content: [{ paragraph: [{ field: 'page' }, { text: ' of ' }, { field: 'pages' }] }] }], contextFrom('w'))
    const now = layOutInSteps(file.reader, fonts)
    now.go(() => true)
    expect([now.done, now.isCurrent(0), now.go(), now.isCurrent(0)]).toEqual([false, false, true, true])
  })
  it('W01 shows letters that are still being typed as they will look once they are written', () => {
    const { file, all, block } = made(many(28) + p(words) + many(10, 'After')), id = block('The quick'), typing = { block: id, from: 4, to: 9, text: words.repeat(3), style: { bold: true } }, shown = documentPages(file.reader, fonts, all, typing), caret = shown.caretAt({ block: id, offset: 4 + typing.text.length })
    did(file, [{ edit: 'setText', at: id, part: { from: 4, to: 9 }, text: [{ text: typing.text, style: typing.style }] }], contextFrom('w'))
    const written = documentPages(file.reader, fonts, shown)
    expect([whatDiffers(shown, written), caret]).toEqual([undefined, written.caretAt({ block: id, offset: 4 + typing.text.length })])
    expect(JSON.stringify(all.page(0))).not.toBe(JSON.stringify(shown.page(0)))
  })
  it('W01 knows the start and the end of a line, and shows the caret at the end of a wrapped line when asked', () => {
    const { all, block } = made(p(words.repeat(3))), id = block('The quick'), first = all.lineOf({ block: id, offset: 5 }), second = all.lineOf({ block: id, offset: first?.to ?? 0 })
    expect([first?.from, second?.from === first?.to, (second?.top ?? 0) > (first?.top ?? 0)]).toEqual([0, true, true])
    const start = all.caretAt({ block: id, offset: first?.to ?? 0 }), end = all.caretAt({ block: id, offset: first?.to ?? 0, endOfLine: true })
    expect([(start?.top ?? 0) > (end?.top ?? 0), (start?.x ?? 0) < (end?.x ?? 0)]).toEqual([true, true])
    expect(all.lineOf({ block: id, offset: first?.to ?? 0, endOfLine: true })).toEqual(first)
  })
  it('W01 goes up and down at the same place across lines, pages and cells', () => {
    const { all, block, text } = made(many(29) + p('On page two.') + table(row(cell('A one', 'A two') + cell('B one')) + row(cell('A last') + cell('B last'))) + p('Below')), x = 300
    const go = (from: string, by: 1 | -1, at = x): string => text(all.upright({ block: block(from), offset: 0 }, at, by))
    expect([go('Line 28.', 1), go('Line 29.', 1), go('On page two.', -1)]).toEqual(['Line 29.', 'On page two.', 'Line 29.'])
    expect([go('On page two.', 1, 90), go('On page two.', 1, 260), go('A one', 1, 90), go('A two', 1, 90), go('B one', 1, 260), go('A last', -1, 90), go('Below', -1, 260), go('B last', 1, 260)]).toEqual(['A one', 'B one', 'A two', 'A last', 'B last', 'A two', 'B last', 'Below'])
    expect([go('Line 1.', -1), go('Below', 1)]).toEqual(['nowhere', 'nowhere'])
    expect(text(all.upright({ block: block('Line 1.'), offset: 0 }, x, 1, { screen: 24 * 10 }))).toBe('Line 11.')
  })
  it('W01 skips the repeated heading row when it goes to the next page of a table', () => {
    const { all, block, text } = made(table(row(cell('Head') + cell('Amount'), '<w:trPr><w:tblHeader/></w:trPr>') + Array.from({ length: 40 }, (_, i) => row(cell(`Row ${i + 1}.`) + cell('x'))).join(''))), last = all.linesOn(0).at(-2)
    expect(last).toBeDefined()
    const under = last === undefined ? undefined : all.upright({ block: last.block, offset: 0 }, 90, 1), number = Number(/\d+/.exec(text(last === undefined ? undefined : { block: last.block, offset: 0 }))?.[0])
    expect([text(under), text(under === undefined ? undefined : all.upright(under, 90, -1)), all.linesOn(1).some((l) => l.block === block('Head'))]).toEqual([`Row ${number + 1}.`, `Row ${number}.`, false])
  })
  it('W05 gives the caret in a header on the page that is asked for', () => {
    const { file } = made(many(80))
    did(file, [{ edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'On every page' }] }], contextFrom('w'))
    const all = documentPages(file.reader, fonts), header = all.linesOn(2).find((l) => l.part === 'header'), place = { block: header?.block ?? all.linesOn(0)[0]?.block ?? '', offset: 3 }
    expect(header).toBeDefined()
    if (header === undefined) return
    expect([0, 1, 2].map((page) => all.caretAt({ ...place, block: header.block }, page)?.page)).toEqual([0, 1, 2])
    expect(all.lineOf({ ...place, block: header.block }, 1)).toEqual({ ...header, page: 1 })
  })
  it('W01 gives the frames of chosen text for the pages that are asked for, and the same ones as for all', () => {
    const { file } = made(many(120))
    did(file, [{ edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'On every page' }] }], contextFrom('w'))
    const all = documentPages(file.reader, fonts), bodies = Array.from({ length: all.count }, (_, i) => all.linesOn(i).filter((l) => l.part === 'body')), from = bodies[0]?.[0], to = bodies.at(-1)?.at(-1)
    expect([from, to].includes(undefined)).toBe(false)
    if (from === undefined || to === undefined) return
    const whole = all.framesOf({ block: from.block, offset: 0 }, { block: to.block, offset: to.to }), one = all.framesOf({ block: from.block, offset: 0 }, { block: to.block, offset: to.to }, { from: 2, to: 2 })
    expect([whole.length, one]).toEqual([120, whole.filter((f) => f.page === 2)])
  })
  it('W01 gives the size of a page, its cells and its pictures with their frames', () => {
    const { file, all } = opened(sampleDocument()), pictures = Array.from({ length: all.count }, (_, i) => all.drawingsOn(i)).flat(), cells = Array.from({ length: all.count }, (_, i) => all.cellsOn(i)).flat()
    expect(all.sizeOf(0)).toEqual({ width: all.page(0)?.width, height: all.page(0)?.height })
    expect(pictures).toMatchObject([{ floating: false, chart: false }])
    expect(cells.filter((c) => c.row === 0).map((c) => [c.column, c.columns])).toEqual([[0, 1], [1, 1], [2, 1]])
    did(file, [{ edit: 'setPosition', shapes: [pictures[0]?.address ?? ''], width: 120 }], contextFrom('w'))
    const now = documentPages(file.reader, fonts, all), after = Array.from({ length: now.count }, (_, i) => now.drawingsOn(i)).flat()
    expect(after.map(({ frame }) => [Math.round(frame.width), Math.round(frame.height)])).toEqual([[120, 60]])
  })
})
