import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, read, readDocument, writeDocument, type Doc, type DocReader } from '@office/doc'
import { loadFonts, type FontBook } from '@office/draw'
import { checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, settling, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'
import { inBothOrders, linesOf, startWith } from './two-authors.ts'

const open = (start: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, start)
const heading = (paragraph: string, level = 1) => ({ paragraph, named: `Heading ${level}` })
const start = startWith([{ edit: 'insertBlocks', where: 'start', blocks: [heading('Results'), { paragraph: 'Net debt fell.' }, heading('By segment', 2), { paragraph: 'Retail grew.' }, heading('Outlook'), { paragraph: 'Nothing changes.' }] }, { edit: 'insertContents', where: 'start' }])
const contents = (file: OpenDocument, pages?: ReturnType<typeof documentPages>): readonly string[] => {
  const part = read(file.reader, { what: 'content', place: undefined, after: undefined, limit: 200, role: 'editor' }, pages), text = 'text' in part ? part.text.map((t) => t.text) : []
  return text.filter((t) => /\t(\?|\d+)$/.test(t)).map((t) => t.replaceAll('\t', '|'))
}
const numbered = (file: OpenDocument, text: string): string => `paragraph ${linesOf(file).filter((l) => l !== '[table]').lastIndexOf(text) + 1}`
const faults = (file: OpenDocument): readonly string[] => checkPackage(OfficePackage.open(writeDocument(file.reader).bytes)).map((f) => f.kind)
const idOfLine = (start: Uint8Array, text: string): string => { const { blocks } = doc.open(start), found = blocks.findLast((b) => b.kind === 'paragraph' && doc.open(start).inline(b.element).text === text); return found?.id ?? '' }

describe('the table of contents follows the headings', () => {
  let fonts: FontBook
  beforeAll(async () => { const folder = new URL('../../../draw/fonts/', import.meta.url); fonts = await loadFonts((file) => readFile(new URL(file, folder))) })
  const ids = { results: idOfLine(start, 'Results'), segment: idOfLine(start, 'By segment'), outlook: idOfLine(start, 'Outlook'), plain: idOfLine(start, 'Net debt fell.') }
  it.each<readonly [string, readonly RawEdit[], readonly string[]]>([
    ['is written anew', [{ edit: 'setText', at: ids.results, text: 'Results of the year' }], ['Results of the year|?', 'By segment|?', 'Outlook|?']],
    ['is deleted', [{ edit: 'deleteBlocks', blocks: [ids.segment] }], ['Results|?', 'Outlook|?']],
    ['is added', [{ edit: 'insertBlocks', where: { before: ids.outlook }, blocks: [heading('Risks')] }], ['Results|?', 'By segment|?', 'Risks|?', 'Outlook|?']],
    ['becomes a heading', [{ edit: 'setParagraphStyle', at: ids.plain, named: 'Heading 2' }], ['Results|?', 'Net debt fell.|?', 'By segment|?', 'Outlook|?']],
    ['is no heading any more', [{ edit: 'setParagraphStyle', at: ids.outlook, named: 'Normal' }], ['Results|?', 'By segment|?']],
    ['is moved', [{ edit: 'moveBlocks', blocks: [ids.outlook], where: { before: ids.results } }], ['Outlook|?', 'Results|?', 'By segment|?']],
    ['gets a number', [{ edit: 'setList', paragraphs: [ids.results, ids.outlook], list: { numbers: '1.' } }], ['1.|Results|?', 'By segment|?', '2.|Outlook|?']],
    ['is split in two', [{ edit: 'splitParagraph', at: ids.segment, offset: 3 }], ['Results|?', 'By|?', 'segment|?', 'Outlook|?']],
    ['comes with its contents in one request', [{ edit: 'updateContents', to: 1 }, { edit: 'deleteBlocks', blocks: [ids.results] }, { edit: 'setText', at: ids.outlook, text: 'End' }], ['End|?']],
    ['is the last one to go', [{ edit: 'deleteBlocks', blocks: [ids.results, ids.segment, ids.outlook] }], []],
  ])('W09 when a paragraph %s, and takes it back exactly', (_what, edits, expected) => {
    const file = open(start), before = file.save(), done = did(file, edits, contextFrom('c'))
    expect(contents(file)).toEqual(expected)
    expect(faults(file)).toEqual([])
    const after = file.save(), copy = open(start)
    copy.replay(done)
    expect(copy.save()).toEqual(after)
    file.takeBack(done)
    expect(file.save()).toEqual(before)
    file.replay(done)
    expect(file.save()).toEqual(after)
  })
  it('W09 gives a new heading far behind its page, in readings and in the file, without an edit of the contents', () => {
    const file = open(start), filler = Array.from({ length: 29 }, (_, i) => [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: `Page ${i}` }] }, { edit: 'insertBreak', where: 'end', kind: 'page' }]).flat()
    did(file, filler, contextFrom('p'))
    did(file, [{ edit: 'insertBlocks', where: 'end', blocks: [heading('Appendix')] }], contextFrom('q'))
    const pages = documentPages(file.reader, fonts), saved = textOfBytes(OfficePackage.open(writeDocument(file.reader, { copy: 'full', pageOf: (b) => pages.numberOf(b) }).bytes).bytes('word/document.xml') ?? new Uint8Array())
    expect(contents(file, pages).at(-1)).toBe('Appendix|30')
    expect(/Appendix[\s\S]*?PAGEREF (\w+)[\s\S]*?separate[\s\S]*?<w:t[^>]*>(\d+)</.exec(saved)?.[2]).toBe('30')
    expect(saved).toContain(`w:name="${/Appendix[\s\S]*?PAGEREF (\w+)/.exec(saved)?.[1] ?? 'none'}"`)
  })
  it('E02 ends the same when two people change two headings, whoever was first', () => {
    const met = inBothOrders(start, [{ edit: 'setText', at: ids.results, text: 'A' }], [{ edit: 'insertBlocks', where: { after: ids.outlook }, blocks: [heading('B')] }])
    expect(met.map((m) => (m.kind === 'both' ? contents(m.file) : m.kind))).toEqual([['A|?', 'By segment|?', 'Outlook|?', 'B|?'], ['A|?', 'By segment|?', 'Outlook|?', 'B|?']])
  })
  const writtenAnew = (file: OpenDocument, at: string): readonly string[] => { const fresh = open(file.save()); did(fresh, [{ edit: 'updateContents', contents: at }], contextFrom('z')); return contents(fresh) }
  it('E02 numbers the lines as the headings, also when a new line moves the numbers of all headings after it', () => {
    const met = inBothOrders(start, [{ edit: 'insertBlocks', where: 'start', blocks: [heading('Summary')] }], [{ edit: 'setNamedStyle', name: 'Normal', style: { bullet: { numbers: '1.' } } }]), [one, other] = met.map((m) => (m.kind === 'both' ? m.file : open(start)))
    expect(met.map((m) => m.kind)).toEqual(['both', 'both'])
    if (one === undefined || other === undefined) return
    expect(contents(one).some((l) => /^\d+\.\|Outlook\|/.test(l))).toBe(true)
    expect(contents(one)).toEqual(contents(other))
    expect(contents(one)).toEqual(writtenAnew(one, 'contents 1'))
  })
  it('E02 gives a second table of contents the headings that somebody else changed at the same moment', () => {
    const met = inBothOrders(start, [{ edit: 'setText', at: ids.results, text: 'A' }], [{ edit: 'insertContents', where: 'end' }]), all = ['A|?', 'By segment|?', 'Outlook|?']
    expect(met.map((m) => (m.kind === 'both' ? contents(m.file) : m.kind))).toEqual([[...all, ...all], [...all, ...all]])
  })
  it('W09 keeps a paragraph that somebody put between its lines', () => {
    const file = open(start), at = file.reader.blocks.findIndex((b) => b.kind === 'paragraph' && file.reader.inline(b.element).text.startsWith('By segment'))
    did(file, [{ edit: 'insertBlocks', where: { after: file.reader.blocks[at]?.id }, blocks: [{ paragraph: 'A remark' }] }], contextFrom('k'))
    did(file, [{ edit: 'setText', at: ids.results, text: 'A' }, { edit: 'deleteBlocks', blocks: [ids.segment] }], contextFrom('l'))
    expect(linesOf(file).slice(at - 1, at + 2)).toEqual(['A\t?', 'A remark', 'Outlook\t?'])
    expect(faults(file)).toEqual([])
  })
  it('W01 moves half of a heading that was split, and the marks that the contents lead to stay whole', () => {
    const file = open(start)
    did(file, [{ edit: 'splitParagraph', at: ids.results, offset: 3 }], contextFrom('m'))
    did(file, [{ edit: 'moveBlocks', blocks: [ids.results], where: 'end' }], contextFrom('n'))
    expect(faults(file)).toEqual([])
    expect(contents(file)).toEqual(['ults|?', 'By segment|?', 'Outlook|?', 'Res|?'])
  })
  it('W09 does not list its own lines when their style becomes a heading', () => {
    const file = open(start)
    did(file, [{ edit: 'setNamedStyle', name: 'Normal', style: {}, headingLevel: 2 }], contextFrom('n'))
    expect(contents(file)).toEqual(['Contents|?', 'Results|?', 'Net debt fell.|?', 'By segment|?', 'Retail grew.|?', 'Outlook|?', 'Nothing changes.|?'])
  })
  it('E08 takes back one heading after somebody else changed another one', () => {
    const file = open(start), first = did(file, [{ edit: 'setParagraphStyle', at: ids.plain, named: 'Heading 1' }], contextFrom('a')), later = did(file, [{ edit: 'setText', at: ids.outlook, text: 'B' }], contextFrom('b'))
    expect(file.clashes(first.touched, later.touched)).toBe(false)
    expect('refusal' in file.accept(first.undo, settling, {}, 'undo')).toBe(false)
    expect(contents(file)).toEqual(['Results|?', 'By segment|?', 'B|?'])
  })
  const r = (text: string, look = ''): string => `<w:r>${look}<w:t xml:space="preserve">${text}</w:t></w:r>`, mark = (kind: string): string => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`, code = (text: string): string => `<w:r><w:instrText xml:space="preserve"> ${text} </w:instrText></w:r>`
  const line = (name: string, text: string, page: string, opening = ''): string => `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9016"/></w:tabs></w:pPr>${opening}<w:hyperlink w:anchor="${name}" w:history="1">${r(text, '<w:rPr><w:i/></w:rPr>')}<w:r><w:tab/></w:r>${mark('begin')}${code(`PAGEREF ${name} \\h`)}${mark('separate')}${r(page)}${mark('end')}</w:hyperlink></w:p>`
  const titled = (id: number, name: string, text: string): string => `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${name}"/>${r(text)}<w:bookmarkEnd w:id="${id}"/></w:p>`
  const uploaded = (first = 'First'): OpenDocument => open(doc.save(readDocument(documentWith(`${line('_Toc1', first, '7', mark('begin') + code('TOC \\o "1-3" \\h \\z \\u') + mark('separate'))}${line('_Toc2', 'Second', '9')}<w:p>${mark('end')}</w:p>${titled(1, '_Toc1', 'First')}${titled(2, '_Toc2', 'Second')}<w:p>${r('Text')}</w:p>`), 'Up').doc))
  it('W09 changes only the line of that heading in an uploaded file, and keeps how the others look', () => {
    const file = uploaded('First, by hand'), before = file.reader.blocks.slice(0, 3).map((b) => b.element)
    did(file, [{ edit: 'setText', at: numbered(file, 'Text'), text: 'Other text' }], contextFrom('u'))
    expect(file.reader.blocks.slice(0, 3).map((b) => b.element)).toEqual(before)
    did(file, [{ edit: 'setText', at: numbered(file, 'Second'), text: 'Third' }], contextFrom('v'))
    expect(contents(file)).toEqual(['First, by hand|7', 'Third|9'])
    expect(file.reader.blocks[0]?.element).toEqual(before[0])
    expect(textOfBytes(OfficePackage.open(writeDocument(file.reader).bytes).bytes('word/document.xml') ?? new Uint8Array())).toMatch(/<w:i\/>[^/]*<\/w:rPr><w:t[^>]*>Third/)
    expect(faults(file)).toEqual([])
  })
})
