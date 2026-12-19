import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, read, readDocument, searchEntries, writeDocument, type Doc, type DocReader } from '@office/doc'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'
import { inBothOrders, linesOf, startWith, type Met } from './two-authors.ts'
import { unlikePairs } from './unlike-pairs.ts'

const lines = (...texts: readonly string[]): RawEdit => ({ edit: 'insertBlocks', where: 'start', blocks: texts.map((paragraph) => ({ paragraph })) })
const open = (start: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, start)
const again = (file: OpenDocument): OpenDocument => open(doc.save(readDocument(writeDocument(file.reader).bytes, 'Again').doc))
const ended = (met: Met): readonly string[] | string => (met.kind === 'both' ? linesOf(met.file) : met.kind)
const bodyOf = (file: OpenDocument): string => textOfBytes(OfficePackage.open(writeDocument(file.reader).bytes).bytes('word/document.xml') ?? new Uint8Array())
const around = (file: OpenDocument): string => (/<w:commentRangeStart[^>]*>([\s\S]*?)<w:commentRangeEnd/.exec(bodyOf(file))?.[1] ?? 'no comment').replaceAll(/<[^>]+>/g, '')
const p = (inside: string): string => `<w:p>${inside}</w:p>`, r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const refers = (at: string, to: string, show?: string): RawEdit => ({ edit: 'addReference', at, to, ...(show === undefined ? {} : { show }) })
const set = (at: string, text: string, part?: { readonly from: number; readonly to: number }): RawEdit => ({ edit: 'setText', at, text, ...(part === undefined ? {} : { part }) })

describe('references to other places of a document', () => {
  let fonts: FontBook
  beforeAll(async () => { const folder = new URL('../../../draw/fonts/', import.meta.url); fonts = await loadFonts((file) => readFile(new URL(file, folder))) })
  it('W09 shows the same words of another paragraph, whoever was first', () => {
    const start = startWith([lines('Rate 10', 'See: '), refers('paragraph 2', 'paragraph 1')])
    expect(linesOf(open(start)).slice(0, 2)).toEqual(['Rate 10', 'See: Rate 10'])
    const met = inBothOrders(start, [set('paragraph 1', '25', { from: 5, to: 7 })], [set('paragraph 2', 'Read', { from: 0, to: 3 })])
    expect(met.map(ended).map((l) => l.slice(0, 2))).toEqual([['Rate 25', 'Read: Rate 25'], ['Rate 25', 'Read: Rate 25']])
  })
  it.each([['a column break', [{ edit: 'insertBreak', where: 'start', kind: 'column' }]], ['a line break', [lines('One\vTwo')]], ['a tab', [lines('One\tTwo')]]] as const)('W09 shows %s of another paragraph, also when somebody else formats the reference meanwhile', (_what, edits) => {
    const start = startWith([...edits, { edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ paragraph: 'See: ' }] }, refers('paragraph 2', 'paragraph 1')])
    expect(unlikePairs(start, [set('paragraph 1', ' more', { from: 1, to: 1 })], [{ edit: 'setTextStyle', at: 'paragraph 2', part: { from: 0, to: 2 }, style: { bold: true } }])).toEqual([])
    const file = open(start), shown = linesOf(file)
    did(file, [{ edit: 'setTextStyle', at: 'paragraph 2', part: { from: 0, to: 2 }, style: { bold: true } }], contextFrom('s'))
    expect(linesOf(file)).toEqual(shown)
  })
  it('W09 follows references to references, in any order', () => {
    for (const order of [[1, 2, 3, 4], [4, 3, 2, 1], [2, 4, 1, 3]]) {
      const at = (n: number): string => `paragraph ${order.indexOf(n) + 1}`, texts = ['ABC', 'See: ', 'Also: ', 'Last: ']
      const file = open(startWith([lines(...order.map((n) => texts[n - 1] ?? '')), refers(at(2), at(1)), refers(at(3), at(2)), refers(at(4), at(3))]))
      did(file, [set(at(1), 'X', { from: 0, to: 2 })], contextFrom('f'))
      expect(order.map((n) => linesOf(file)[order.indexOf(n)])).toEqual(order.map((n) => ['XC', 'See: XC', 'Also: See: XC', 'Last: Also: See: XC'][n - 1]))
    }
  })
  it('W09 leaves what stands in two references that lead to each other', () => {
    const marked = (id: number, name: string, inside: string): string => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inside}<w:bookmarkEnd w:id="${id}"/>`, field = (to: string): string => `<w:fldSimple w:instr=" REF ${to} ">${r('old')}</w:fldSimple>`
    const file = open(doc.save(readDocument(documentWith(p(marked(1, 'One', `${r('a ')}${field('Two')}`)) + p(marked(2, 'Two', `${r('b ')}${field('One')}`)) + p(r('Last'))), 'Round').doc))
    did(file, [set('paragraph 1', 'x', { from: 0, to: 1 })], contextFrom('f'))
    expect(linesOf(file)).toEqual(['x old', 'b old', 'Last'])
  })
  it('W09 gives the number of a page to readings, to search, to the drawing and to the file, also in a header', () => {
    const target = p(`<w:bookmarkStart w:id="1" w:name="Target"/>${r('Result')}<w:bookmarkEnd w:id="1"/>`), field = `<w:fldSimple w:instr=" PAGEREF Target ">${r('1')}</w:fldSimple>`
    const file = open(doc.save(readDocument(documentWith(p(r('See: ') + field) + target), 'Fields').doc)), context = contextFrom('f')
    did(file, [{ edit: 'insertBreak', where: { after: 'paragraph 1' }, kind: 'page' }], context)
    did(file, [{ edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'Top: ' }] }], context)
    const header = file.reader.stories.find((s) => s.container.name === 'w:hdr'), id = header?.blocks[0]?.attributes['k'] ?? ''
    did(file, [refers(id, 'paragraph 3', 'page')], context)
    const pages = documentPages(file.reader, fonts), content = read(file.reader, { what: 'content', place: undefined, after: undefined, limit: 50, role: 'editor' }, pages), saved = OfficePackage.open(writeDocument(file.reader, { copy: 'full', pageOf: (b) => pages.numberOf(b) }).bytes)
    expect(JSON.stringify(content)).toContain('See: 2')
    expect(JSON.stringify(content)).toContain('Top: 2')
    expect(searchEntries(file.reader, pages).map((e) => e.text)).toEqual(expect.arrayContaining(['See: 2', 'Top: 2']))
    expect(textOfBytes(saved.bytes(header?.path ?? '') ?? new Uint8Array()).replaceAll(/<[^>]+>/g, '')).toContain('Top:')
    expect(textOfBytes(saved.bytes(header?.path ?? '') ?? new Uint8Array())).toMatch(/>2</)
  })
})

describe('comments on words', () => {
  const start = startWith([lines('Net debt 48.2', 'Other')]), comment: RawEdit = { edit: 'addComment', at: 'paragraph 1 "48.2"', text: 'Check this' }
  it('M01 keeps both of two comments that carry the same number in an uploaded file', () => {
    const file = open(start), part = 'word/comments.xml'
    did(file, [comment, { edit: 'addComment', at: 'paragraph 2', text: 'And this' }], contextFrom('n'))
    const pack = OfficePackage.open(writeDocument(file.reader).bytes), xml = textOfBytes(pack.bytes(part) ?? new Uint8Array()), numbers = [...xml.matchAll(/<w:comment w:id="(\d+)"/g)].map((m) => m[1] ?? '')
    pack.setBytes(part, bytesOfText(xml.replace(`<w:comment w:id="${numbers[1] ?? ''}"`, `<w:comment w:id="${numbers[0] ?? ''}"`)))
    const uploaded = open(doc.save(readDocument(pack.save(), 'Twice').doc)), said = (f: OpenDocument): readonly string[] => f.reader.margin.comments.map((c) => c.text).toSorted()
    expect(new Set(numbers).size).toBe(2)
    expect(said(uploaded)).toEqual(['And this', 'Check this'])
    did(uploaded, [{ edit: 'addComment', at: 'paragraph 2', text: 'A third' }], contextFrom('o'))
    expect(said(again(uploaded))).toEqual(['A third', 'And this', 'Check this'])
  })
  it('M01 leaves the comments of an uploaded file as they are, also where the file lists them in another order than the page', () => {
    const file = open(start), part = 'word/comments.xml'
    did(file, [comment, { edit: 'addComment', at: 'paragraph 2', text: 'And this' }], contextFrom('n'))
    const pack = OfficePackage.open(writeDocument(file.reader).bytes), [first = '', second = ''] = textOfBytes(pack.bytes(part) ?? new Uint8Array()).match(/<w:comment .*?<\/w:comment>/gs) ?? []
    const turned = textOfBytes(pack.bytes(part) ?? new Uint8Array()).replace(`${first}${second}`, `${second}<!-- kept -->${first}`)
    pack.setBytes(part, bytesOfText(turned))
    const uploaded = open(doc.save(readDocument(pack.save(), 'Turned').doc))
    expect(textOfBytes(OfficePackage.open(writeDocument(uploaded.reader).bytes).bytes(part) ?? new Uint8Array())).toBe(turned)
  })
  it('M01 keeps a comment on its words when their paragraph is split, after the file was saved and opened again', () => {
    let file = open(start)
    did(file, [comment], contextFrom('a'))
    for (const [i, offset] of [4, 5].entries()) {
      file = again(file)
      did(file, [{ edit: 'splitParagraph', at: `paragraph ${i + 1}`, offset }], contextFrom(`s${i}`))
      expect(file.reader.margin.comments.map((c) => file.reader.addressOf(c.at))).toEqual([i === 0 ? 'paragraph 2 "48.2"' : 'paragraph 3'])
      expect(around(file)).toBe('48.2')
    }
    expect(again(file).reader.margin.comments).toHaveLength(1)
    did(file, [{ edit: 'joinParagraphs', first: 'paragraph 2' }], contextFrom('j'))
    expect([around(file), file.reader.margin.comments.map((c) => file.reader.addressOf(c.at))]).toEqual(['48.2', ['paragraph 2 "48.2"']])
  })
  it('M01 keeps an imported comment when all words of its paragraph are written anew', () => {
    const file = open(start)
    did(file, [comment], contextFrom('a'))
    const next = again(file)
    did(next, [set('paragraph 1', 'All new')], contextFrom('b'))
    expect(next.reader.margin.comments.map((c) => next.reader.addressOf(c.at))).toEqual(['paragraph 1'])
    expect(again(next).reader.margin.comments).toHaveLength(1)
  })
  it.each<readonly [string, RawEdit, readonly string[]]>([
    ['splits the paragraph before them', { edit: 'splitParagraph', at: 'paragraph 1', offset: 9 }, ['clash', '48.2']], ['splits the paragraph in them', { edit: 'splitParagraph', at: 'paragraph 1', offset: 11 }, ['clash', '48']],
    ['writes before them', set('paragraph 1', 'Gross', { from: 0, to: 3 }), ['48.2', '48.2']], ['writes over them', set('paragraph 1', '50', { from: 9, to: 13 }), ['clash', '50']],
    ['writes the same words again', set('paragraph 1', ' and 48.2', { from: 13, to: 13 }), ['clash', '48.2']],
  ])('M01 never puts a comment on other words when somebody else %s', (_what, other, expected) => {
    expect(inBothOrders(start, [other], [comment]).map((m) => (m.kind === 'both' ? around(m.file) : 'clash'))).toEqual(expected)
  })
})
