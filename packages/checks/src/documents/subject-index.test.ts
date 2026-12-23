import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { doc, documentPages, read, readDocument, writeDocument, type DocReader } from '@office/doc'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { everyElement, OfficePackage, textOf } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { contextFrom, did, openedFrom, settling } from './sample-document.ts'
let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
})
const edit = 'setSubjectIndex'
const levels = ['Income', 'Retail']
const flat = (all: readonly Instruction[]): readonly Instruction[] =>
  all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
function inspect(file: DocReader) {
  const pages = documentPages(file, fonts)
  const part = read(file, { what: 'content', place: undefined, after: undefined, limit: 100, role: 'editor' }, pages)
  if (isRefusal(part) || part.text === undefined) throw Error('Missing document text')
  const lines = part.text.map((p) => p.text)
  const saved = writeDocument(file, { copy: 'full', pageOf: pages.numberOf }).bytes
  const xml = OfficePackage.open(saved).xml('word/document.xml')
  if (xml === undefined) throw Error('Missing Word document')
  const nodes = [...everyElement(xml)]
  const codes = nodes.filter((e) => e.name === 'w:instrText').map((e) => textOf(e).trim())
  const targets = nodes.filter((e) => e.name === 'w:bookmarkStart').map((e) => e.attributes['w:name'])
  const links = nodes.filter((e) => e.name === 'w:hyperlink').map((e) => [e.attributes['w:anchor'], textOf(e)])
  const drawn = Array.from({ length: pages.count }, (_, i) =>
    flat(pages.page(i)?.instructions ?? [])
      .flatMap((piece) => (piece.kind === 'glyphs' ? [piece.text] : []))
      .join(''),
  ).join('\n')
  return { saved, lines, codes, targets, links, drawn }
}
function example() {
  const file = openedFrom(doc.empty('Index'))
  const context = contextFrom('s')
  did(
    file,
    [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Alpha', 'Beta', 'Chapter', 'Delta', 'Second'].map((paragraph) => ({ paragraph })),
      },
    ],
    context,
  )
  const ids = file.reader.blocks.map((b) => b.id)
  const [first, second, third, fourth] = ids
  if (first === undefined || second === undefined || third === undefined || fourth === undefined)
    throw Error('Missing paragraphs')
  return { file, context, first, second, third, fourth }
}
it('W06 W09 follows a marked paragraph across section boundaries and writes the new page to Word [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const { file, context, first, third, fourth } = example()
  did(
    file,
    [
      { edit: 'insertBreak', kind: 'section', where: { after: third } },
      { edit: 'setPageNumbers', section: 'section 2', start: 7 },
    ],
    context,
  )
  const mark = file.request([{ edit, at: first, levels }], context, settling)
  expect(mark).not.toHaveProperty('refusal')
  const start = inspect(file.reader)
  expect(start.lines.slice(-2)).toEqual(['Subject index', 'Income › Retail  1'])
  expect(start.codes).toContain('XE "Income:Retail"')
  const [target] = start.targets
  expect(target).toMatch(/^_Idx/)
  expect(start.links).toEqual([[target, '1']])
  did(file, [{ edit: 'moveBlocks', blocks: [first], where: { after: fourth } }, { edit }], context)
  const moved = inspect(file.reader)
  expect(moved.lines.slice(-2)).toEqual(['Subject index', 'Income › Retail  7'])
  expect(moved.targets).toEqual(start.targets)
  expect(moved.links).toEqual([[target, '7']])
  expect(moved.drawn.replaceAll(/\s+/g, '')).toContain('Income›Retail7')
  const reopened = openedFrom(doc.save(readDocument(moved.saved, 'Index').doc))
  did(reopened, [{ edit }], context)
  const again = inspect(reopened.reader)
  expect(again.lines).toEqual(moved.lines)
  expect(again.links).toEqual(moved.links)
})
it('W06 W09 compacts repeated pages and consecutive labels and sorts Swedish terms by levels [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const { file, context, first, second, third, fourth } = example()
  did(
    file,
    [
      { edit: 'insertBreak', kind: 'page', where: { after: third } },
      { edit: 'insertBreak', kind: 'page', where: { after: second } },
    ],
    context,
  )
  const marked = file.request(
    [first, second, third, fourth].map((at) => ({ edit, at, levels })),
    context,
    settling,
  )
  expect(marked).not.toHaveProperty('refusal')
  const entry = inspect(file.reader)
  expect(entry.lines.at(-1)).toBe('Income › Retail  1–3')
  expect(entry.drawn.replaceAll(/\s+/g, '')).toContain('Income›Retail1–3')
  expect(entry.codes.filter((code) => code === 'XE "Income:Retail"')).toHaveLength(4)
  did(
    file,
    [
      { edit, at: second, levels: ['Äpple'] },
      { edit, at: second, levels: ['Zulu'] },
      { edit, at: second, levels: ['Åland'], collation: 'sv' },
    ],
    context,
  )
  expect(inspect(file.reader).lines.slice(-3)).toEqual(['Zulu  1', 'Åland  1', 'Äpple  1'])
  did(file, [{ edit, at: third, levels, remove: true }], context)
  expect(inspect(file.reader).lines.slice(-4)).toEqual(['Income › Retail  1, 3', 'Zulu  1', 'Åland  1', 'Äpple  1'])
  did(file, [{ edit, remove: true }], context)
  const plain = inspect(file.reader)
  expect(plain.lines).not.toContain('Subject index')
  expect(plain.targets).toHaveLength(0)
  expect(plain.codes).toHaveLength(0)
})
