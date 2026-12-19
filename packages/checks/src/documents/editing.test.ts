import { OpenArtifact, type Context, type RawEdit } from '@office/core'
import { doc, read, readDocument, saveSnapshot, writeDocument, type Doc, type DocReader } from '@office/doc'
import { checkPackage, OfficePackage, writeXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { contextFrom, did, sampleDocument, settling } from './sample-document.ts'
import { documentWith, trackedDocument } from './tracked-document.ts'

interface Open { readonly file: OpenArtifact<DocReader, Doc>; readonly context: Context; readonly reader: DocReader }
const opened = (bytes: Uint8Array): Open => { const file = new OpenArtifact<DocReader, Doc>(doc, bytes); return { file, context: contextFrom('v'), get reader() { return file.reader } } }
const from = (body: string): Open => opened(saveSnapshot(readDocument(documentWith(body), 'Edited').doc))
const does = ({ file, context }: Open, ...edits: readonly RawEdit[]): void => { did(file, edits, context) }
const made = (...blocks: readonly object[]): Open => { const file = opened(doc.empty('New')); does(file, { edit: 'insertBlocks', where: 'start', blocks }); return file }
const refused = ({ file, context }: Open, edit: RawEdit): unknown => { const done = file.request([edit], context, settling); return 'refusal' in done ? done.refusal.message : done }
const entries = (file: Open): readonly (readonly [string, string])[] => { const all = read(file.reader, { what: 'content', place: undefined, after: undefined, limit: 500, role: 'editor' }); return 'text' in all ? all.text.map((t) => [t.kind, t.text] as const) : [] }
const texts = (file: Open): readonly string[] => entries(file).map(([, text]) => text), kinds = (file: Open): readonly string[] => entries(file).map(([kind]) => kind)
const bold = (file: Open, at = 0): readonly (readonly [string, boolean])[] => {
  const p = file.reader.blocks[at]?.element, all = p === undefined ? undefined : file.reader.inline(p)
  return p === undefined || all === undefined ? [] : all.pieces.filter((x) => x.kind === 'text').map((x) => [all.text.slice(x.from, x.to), file.reader.formatting.run(x.run, p).bold] as const)
}
const run = (text: string, look = ''): string => `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`

const shapes = ({ reader }: Open): readonly string[] => reader.body.blocks.map((b) => b.name)

describe('editing a document', () => {
  it.each<readonly [string, RawEdit, readonly string[]]>([
    ['words', { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Summary', named: 'Heading 1' }] }, ['w:p']], ['words at the start', { edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Summary' }] }, ['w:p']],
    ['a table, which needs a paragraph behind it', { edit: 'addTable', where: 'end', content: [['a', 'b']] }, ['w:tbl', 'w:p']], ['a picture', { edit: 'addPicture', where: 'end', upload: 'u_logo', description: 'A logo' }, ['w:p']],
  ])('W01 gives a new document %s without an empty line above', (_what, edit, after) => {
    const file = opened(doc.empty('New')), before = file.file.save()
    const back = did(file.file, [edit], file.context)
    expect(shapes(file)).toEqual([...after, 'w:sectPr'])
    file.file.takeBack(back)
    expect(file.file.save()).toEqual(before)
  })
  it('W01 keeps an empty line that stands below other words', () => {
    const file = opened(doc.empty('New'))
    does(file, { edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'One' }, { paragraph: '' }] }, { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Two' }] })
    expect(shapes(file)).toEqual(['w:p', 'w:p', 'w:p', 'w:sectPr'])
  })
  it('W01 replaces words that lie over several looks, and keeps the look of what stays', () => {
    const file = made({ paragraph: [{ text: 'Margins ' }, { text: 'widened', style: { bold: true } }, { text: ' again' }] })
    does(file, { edit: 'replaceText', find: 'ns wid', replacement: 'n got wid' })
    expect(texts(file)).toEqual(['Margin got widened again'])
    expect(bold(file).filter(([, b]) => b).map(([t]) => t).join('')).toBe('ened')
  })
  it('W01 splits a paragraph and joins it again without losing a look, a letter or an emoji', () => {
    const file = made({ paragraph: [{ text: 'Growth 👩‍👩‍👧 in ' }, { text: '東京', style: { bold: true } }, { text: ' slows' }] }), before = bold(file)
    does(file, { edit: 'splitParagraph', at: 'paragraph 1', offset: 'Growth 👩‍👩‍👧 in 東'.length })
    expect(texts(file)).toEqual(['Growth 👩‍👩‍👧 in 東', '京 slows'])
    does(file, { edit: 'joinParagraphs', first: 'paragraph 1' })
    expect(texts(file)).toEqual(['Growth 👩‍👩‍👧 in 東京 slows'])
    expect(bold(file).filter(([, b]) => b).map(([t]) => t).join('')).toBe(before.filter(([, b]) => b).map(([t]) => t).join(''))
    expect(refused(file, { edit: 'splitParagraph', at: 'paragraph 1', offset: 8 })).toBe('Offset 8 is in the middle of one sign, such as an emoji. Take 7 or 9')
    expect(refused(file, { edit: 'setTextStyle', at: 'paragraph 1', part: { from: 0, to: 8 }, style: { bold: true } })).toContain('in the middle of one sign')
  })
  it('W01 changes a style everywhere it is used, but not where a paragraph says something else', () => {
    const file = made({ paragraph: 'One', named: 'Heading 1' }, { paragraph: [{ text: 'Two', style: { bold: false } }], named: 'Heading 1' }, { paragraph: 'Three' })
    does(file, { edit: 'setNamedStyle', name: 'Heading 1', kind: 'paragraph', text: { bold: true } })
    expect([bold(file)[0]?.[1], bold(file, 1)[0]?.[1], bold(file, 2)[0]?.[1]]).toEqual([true, false, false])
    expect(refused(file, { edit: 'setParagraphStyle', at: 'paragraph 3', named: 'Headline' })).toContain('Headline')
  })
  it('W02 goes on counting past a table, starts each new list at 1, and counts levels for themselves', () => {
    const one = { bullet: { numbers: '1.' } } as const, file = made({ paragraph: 'a', style: one }, { paragraph: 'b', style: { bullet: { numbers: '1.' }, level: 2 } }, { paragraph: 'c', style: { bullet: { numbers: '1.' }, level: 2 } }, { paragraph: 'd', style: one }, { paragraph: 'Text' }, { paragraph: 'e' }, { paragraph: 'f' })
    does(file, { edit: 'addTable', where: { after: 'paragraph 2' }, content: [['x']] }, { edit: 'setList', paragraphs: ['paragraph 6', 'paragraph 7'], list: { numbers: '1.' } })
    const said = kinds(file).filter((k) => k.startsWith('list'))
    expect([said[0], said[3], said[4], said[5], new Set(said.slice(1, 3)).size]).toEqual(['list item 1.', 'list item 2.', 'list item 1.', 'list item 2.', 2])
    does(file, { edit: 'deleteBlocks', blocks: ['paragraph 1'] })
    expect(kinds(file).filter((k) => k.startsWith('list')).at(2)).toBe('list item 1.')
  })
  it('W03 keeps merged cells whole when rows and columns come and go', () => {
    const file = made({ table: { content: [['a', 'b', 'c'], ['d', 'e', 'f'], ['g', 'h', 'i']] } })
    does(file, { edit: 'mergeTableCells', table: 'table 1', cells: 'A1:B2', merge: true }, { edit: 'insertTableRows', table: 'table 1', before: 2, content: [['', '', 'new']] }, { edit: 'insertTableColumns', table: 'table 1', before: 2 })
    expect(texts(file)[0]?.split('\n').length).toBe(4)
    does(file, { edit: 'mergeTableCells', table: 'table 1', cells: 'A1:C3', merge: false }, { edit: 'deleteTableRows', table: 'table 1', rows: [2] }, { edit: 'deleteTableColumns', table: 'table 1', columns: [2] })
    expect(texts(file)[0]?.split('\n').at(-1)).toBe('g | h | i')
    expect(refused(file, { edit: 'setTableCells', table: 'table 1', cells: 'D1', content: [['x']] })).toEqual(expect.any(String))
  })
  it('W03 puts a table behind the one whose cell is named, also when a content control stands around the cell or its row', () => {
    const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${run(text)}</w:p></w:tc>`, control = (inside: string): string => `<w:sdt><w:sdtPr/><w:sdtContent>${inside}</w:sdtContent></w:sdt>`
    const file = from(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${control(cell('First'))}</w:tr>${control(`<w:tr>${cell('Second')}</w:tr>`)}</w:tbl><w:p/>`)
    for (const place of ['table 1 A1', 'table 1 A2']) does(file, { edit: 'addTable', where: { after: place }, content: [[place]] })
    expect(checkPackage(OfficePackage.open(writeDocument(file.reader).bytes))).toEqual([])
    expect(writeXml(file.reader.body.container, false).replaceAll(/<[^>]+>/g, '|').split('|').filter((t) => t !== '')).toEqual(['First', 'Second', 'table 1 A2', 'table 1 A1'])
  })
  it('W03 edits a table inside a cell of another table', () => {
    const cell = (inside: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inside}</w:tc>`, table = (inside: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(inside)}</w:tr></w:tbl>`
    const file = from(`${table(`<w:p>${run('Outside')}</w:p>${table(`<w:p>${run('Inside')}</w:p>`)}<w:p/>`)}<w:p/>`)
    does(file, { edit: 'replaceText', find: 'Inside', replacement: 'Deep' })
    expect(texts(file).join()).toContain('Deep')
    expect(texts(file).join()).toContain('Outside')
  })
  it('W06 makes the table of contents again after headings move, go and change', () => {
    const file = made({ paragraph: 'First', named: 'Heading 1' }, { paragraph: 'Deep', named: 'Heading 3' }, { paragraph: 'Second', named: 'Heading 1' })
    does(file, { edit: 'insertContents', where: 'start', from: 1, to: 3 })
    const lines = (): readonly string[] => texts(file).filter((t) => t.includes('\t')).map((t) => t.split('\t')[0] ?? '')
    expect(lines()).toEqual(['First', 'Deep', 'Second'])
    does(file, { edit: 'moveBlocks', blocks: ['Second'], where: { before: 'First' } }, { edit: 'updateContents', to: 2 })
    expect(lines()).toEqual(['Second', 'First'])
  })
  it('W07 accepts or rejects everything, or only what one person changed', () => {
    const accepted = opened(trackedDocument()), rejected = opened(trackedDocument()), some = opened(trackedDocument())
    does(accepted, { edit: 'reviewChanges', changes: 'all', accept: true })
    does(rejected, { edit: 'reviewChanges', changes: 'all', accept: false })
    does(some, { edit: 'reviewChanges', changes: 'all', by: 'Ann', accept: true })
    expect(texts(accepted)).toEqual(['Revenue grew 12% this year.', 'First half. Second half.', 'A new paragraph.', 'Bold now', ' before.', 'A | B\nNew | ', 'After: Moved words'])
    expect(texts(rejected)).toEqual(['Revenue grew 10% this year.', 'First half. ', 'Second half.', 'Bold now', 'Moved words before.', 'A | B', 'After: '])
    expect(texts(some)).toEqual(expect.arrayContaining(['Revenue grew 12% this year.', 'After: Moved words']))
    expect(refused(accepted, { edit: 'reviewChanges', changes: 'all', accept: true })).toBe('There are no tracked changes in this document')
    expect(refused(some, { edit: 'reviewChanges', changes: 'all', by: 'Ann', accept: true })).toBe('There are no changes by Ann there')
  })
  it('W09 counts captions again when one comes before them, and references say the new number', () => {
    const file = opened(sampleDocument())
    does(file, { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'See ' }] })
    does(file, { edit: 'addReference', at: `paragraph ${file.reader.blocks.filter((b) => b.kind === 'paragraph').length}`, to: 'picture 1', show: 'number' })
    expect(texts(file)).toContain('See Figure 1')
    does(file, { edit: 'addPicture', where: 'start', upload: 'u_logo', description: 'Another' }, { edit: 'addCaption', at: 'picture 1', text: 'A new one' })
    expect(texts(file).filter((t) => t.startsWith('Figure'))).toEqual(['Figure 1: A new one', 'Figure 2: The logo'])
    expect(texts(file).filter((t) => t.startsWith('See'))).toEqual(['See Figure 2'])
  })
})
