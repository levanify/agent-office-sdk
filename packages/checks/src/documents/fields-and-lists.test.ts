import { readFile } from 'node:fs/promises'
import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, readDocument, writeDocument, type Doc, type DocReader } from '@office/doc'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, settling, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'
import { startWith } from './two-authors.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  flat = (all: readonly Instruction[]): readonly Instruction[] =>
    all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const p = (inside: string): string => `<w:p>${inside}</w:p>`,
  r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`,
  simple = (code: string, shown: string, more = ''): string =>
    `<w:fldSimple w:instr=" ${code} "${more}>${r(shown)}</w:fldSimple>`
const complex = (code: string, shown: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const target = p(`<w:bookmarkStart w:id="1" w:name="Target"/>${r('Result')}<w:bookmarkEnd w:id="1"/>`)

describe('fields, lists and merged cells', () => {
  let fonts: FontBook
  beforeAll(async () => {
    fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  })
  const pagesOf = (reader: DocReader): readonly string[] => {
    const all = documentPages(reader, fonts)
    return Array.from({ length: all.count }, (_, i) =>
      flat(all.page(i)?.instructions ?? [])
        .flatMap((x) => (x.kind === 'glyphs' ? [x.text] : []))
        .join(''),
    )
  }
  const opened = (bytes: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, bytes)
  const saved = (file: DocReader): string => {
    const all = documentPages(file, fonts)
    return textOfBytes(
      OfficePackage.open(writeDocument(file, { copy: 'full', pageOf: (b) => all.numberOf(b) }).bytes).bytes(
        'word/document.xml',
      ) ?? new Uint8Array(),
    )
  }
  const withField = (field: string): OpenDocument => {
    const { doc: made } = readDocument(documentWith(p(r('See: ') + field) + target), 'Fields')
    return opened(doc.save(made))
  }
  const pushed: readonly RawEdit[] = [{ edit: 'insertBreak', where: { after: 'paragraph 1' }, kind: 'page' }]

  it.each([
    ['simple', simple('PAGEREF Target', '1')],
    ['complex', complex('PAGEREF Target \\h', '1')],
  ])('W09 shows the page that a place is on now, for a %s field', (_kind, field) => {
    const file = withField(field)
    expect(pagesOf(file.reader)[0]).toContain('See: 1')
    did(file, pushed, contextFrom('f'))
    expect(pagesOf(file.reader)[0]).toContain('See: 2')
    const xml = saved(file.reader)
    expect(xml).toMatch(/PAGEREF Target[\s\S]*>2</)
    expect(xml).not.toContain('w:dirty')
  })
  it.each([
    ['is locked', simple('PAGEREF Target', '7', ' w:fldLock="1"')],
    ['leads nowhere', simple('PAGEREF Nowhere', '7')],
    ['is written in another way', simple('PAGEREF Target \\* roman', '7')],
  ])('W09 leaves the number of a reference that %s', (_why, field) => {
    const file = withField(field)
    did(file, pushed, contextFrom('f'))
    expect(pagesOf(file.reader)[0]).toContain('See: 7')
    expect(saved(file.reader)).toContain('>7<')
  })
  it('W09 writes two references to one place with the same page and asks Word to refresh neither [cap:DO-48]', () => {
    const file = withField(simple('PAGEREF Target', '1') + complex('PAGEREF Target', '1'))
    did(file, pushed, contextFrom('f'))
    const xml = saved(file.reader)
    expect(xml.match(/>2</g)).toHaveLength(2)
    expect(xml).not.toContain('w:dirty')
  })
  it('F01 changes no page number in a file that nobody has edited', () => {
    expect(saved(withField(simple('PAGEREF Target', '9')).reader)).toContain('>9<')
  })
  it('W05 draws two fields that stand next to each other twice', () => {
    for (const field of [simple('PAGE', '1'), complex('PAGE', '1')])
      expect(pagesOf(withField(field + field).reader)[0]).toContain('See: 11')
  })
  it('W02 counts two lists by themselves, also when their paragraphs stand between each other', () => {
    const file = opened(
      startWith([
        { edit: 'insertBlocks', where: 'start', blocks: ['A', 'B', 'C', 'D'].map((paragraph) => ({ paragraph })) },
      ]),
    )
    for (const paragraphs of [
      ['paragraph 1', 'paragraph 3'],
      ['paragraph 2', 'paragraph 4'],
    ])
      did(
        file,
        [{ edit: 'setList', paragraphs, list: { numbers: '1.' } }],
        contextFrom(paragraphs.join('').replaceAll(/\W/g, '')),
      )
    expect(file.reader.blocks.map((b) => file.reader.label(b.id)?.text)).toEqual(['1.', '1.', '2.', '2.'])
    const definitions = new Set(
      [
        ...textOfBytes(
          OfficePackage.open(writeDocument(file.reader).bytes).bytes('word/numbering.xml') ?? new Uint8Array(),
        ).matchAll(/<w:num w:numId="\w+"[^>]*><w:abstractNumId w:val="(\w+)"/g),
      ].map((m) => m[1]),
    )
    expect(definitions.size).toBe(2)
  })
  it.each([
    ['both lists begin anew', true, true, ['1.A', '1.B', '2.C', '3.D']],
    ['the second list begins anew', false, true, ['1.A', '1.B', '2.C', '3.D']],
    ['no list begins anew', false, false, ['1.A', '2.B', '3.C', '4.D']],
  ])(
    'W02 counts two lists of a file that share one definition as other office programs do, when %s',
    (_how, first, second, expected) => {
      const lists: readonly RawEdit[] = [
          [1, 3],
          [2, 4],
        ].map((at) => ({ edit: 'setList', paragraphs: at.map((n) => `paragraph ${n}`), list: { numbers: '1.' } })),
        texts: RawEdit = {
          edit: 'insertBlocks',
          where: 'start',
          blocks: ['A', 'B', 'C', 'D'].map((paragraph) => ({ paragraph })),
        }
      const pack = OfficePackage.open(writeDocument(doc.open(startWith([texts, ...lists]))).bytes),
        part = 'word/numbering.xml',
        [one = '', two = ''] = [
          ...textOfBytes(pack.bytes(part) ?? new Uint8Array()).matchAll(/<w:num w:numId="(\w+)"/g),
        ].map((m) => m[1] ?? '')
      const level = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>',
        num = (id: string, anew: boolean): string =>
          `<w:num w:numId="${id}"><w:abstractNumId w:val="1"/>${anew ? '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' : ''}</w:num>`
      pack.setBytes(
        part,
        bytesOfText(
          `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="1">${level}</w:abstractNum>${num(one, first)}${num(two, second)}</w:numbering>`,
        ),
      )
      const { doc: made } = readDocument(pack.save(), 'Lists')
      expect(
        made.blocks.slice(0, 4).map((b) => `${made.label(b.id)?.text ?? ''}${made.inline(b.element).text}`),
      ).toEqual(expected)
    },
  )
  it.each([
    ['beside', 'A1:B1', 'B1'],
    ['under', 'A1:A2', 'A2'],
    ['in a block of cells', 'B1:C2', 'C2'],
  ])(
    'W03 refuses to write into a cell %s a merged one that covers it, and names the one to write into',
    (_where, merged, cell) => {
      const file = opened(
          startWith([
            {
              edit: 'addTable',
              where: 'start',
              content: [
                ['a', 'b', 'c'],
                ['d', 'e', 'f'],
                ['g', 'h', 'i'],
              ],
            },
            { edit: 'mergeTableCells', table: 'table 1', cells: merged, merge: true },
          ]),
        ),
        before = file.save()
      const done = file.request(
        [{ edit: 'setTableCells', table: 'table 1', cells: cell, content: [['999']] }],
        contextFrom('m'),
        settling,
      )
      expect('refusal' in done ? done.refusal.message : 'done').toContain(`Write into ${merged.slice(0, 2)}`)
      expect(file.save()).toEqual(before)
      did(
        file,
        [{ edit: 'setTableCells', table: 'table 1', cells: merged.slice(0, 2), content: [['999']] }],
        contextFrom('n'),
      )
      expect(pagesOf(file.reader)[0]).toContain('999')
    },
  )
})
