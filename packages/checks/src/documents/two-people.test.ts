import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, emptyDocument, readDocument, saveSnapshot, writeDocument, type Doc, type DocReader } from '@office/doc'
import { checkPackage, OfficePackage, writeXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { contextFrom, did, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'
import { bothOrders, inBothOrders, linesOf, startWith, undoneAfter, type Met } from './two-authors.ts'

const lines = (...texts: readonly string[]): Uint8Array => startWith([{ edit: 'insertBlocks', where: 'start', blocks: texts.map((paragraph) => ({ paragraph })) }])
const fromXml = (body: string): Uint8Array => saveSnapshot(readDocument(documentWith(body), 'Made').doc)
const p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
const open = (start: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, start)
const ended = (met: Met): readonly string[] | string => (met.kind === 'both' ? linesOf(met.file) : met.kind)
const faults = (file: OpenDocument): readonly string[] => checkPackage(OfficePackage.open(writeDocument(file.reader).bytes)).map((f) => f.kind)
const bodyOf = (file: OpenDocument): string => writeXml(file.reader.tree(file.reader.main) ?? { name: '', attributes: {}, children: [] }, false)
const note = (at: string, text: string): readonly RawEdit[] => [{ edit: 'addFootnote', at, text }]
const link = (at: string): readonly RawEdit[] => [{ edit: 'setHyperlink', at, to: 'https://example.com' }]

describe('two people who change one document at the same time', () => {
  it('E02 keeps a new text in a paragraph that somebody else moves, in either order', () => {
    const { one, other } = bothOrders(lines('Alpha', 'Beta'), [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: 'end' }], [{ edit: 'setText', at: 'paragraph 1', text: 'UPDATED' }])
    expect([ended(one), ended(other)]).toEqual([['Beta', 'UPDATED'], ['Beta', 'UPDATED']])
  })
  it('E02 keeps a new row and a new text in a table that somebody else moves', () => {
    const start = startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ table: { content: [['A', 'B'], ['C', 'D']] } }, { paragraph: 'After' }] }])
    const { one, other } = bothOrders(start, [{ edit: 'moveBlocks', blocks: ['table 1'], where: 'end' }], [{ edit: 'insertTableRows', table: 'table 1', before: 2, content: [['new', '5']] }, { edit: 'setTableCells', table: 'table 1', cells: 'A1', content: [['changed']] }])
    for (const met of [one, other]) expect(met.kind === 'both' ? bodyOf(met.file).replaceAll(/<[^>]+>/g, '|').split('|').filter((t) => t !== '') : met.kind).toEqual(['After', 'changed', 'B', 'new', '5', 'C', 'D'])
  })
  it('E02 asks again when two people move one block, or one puts something behind a block that the other one moves', () => {
    const start = lines('Alpha', 'Beta', 'Gamma'), move: readonly RawEdit[] = [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: 'end' }]
    for (const second of [[{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: 'paragraph 2' } }], [{ edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ paragraph: 'B' }] }]]) { const { one, other } = bothOrders(start, move, second); expect([ended(one), ended(other)]).toEqual(['clash', 'clash']) }
  })
  it.each([
    ['blocks', lines('Alpha', 'Beta'), (who: string): RawEdit => ({ edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ paragraph: who }] })],
    ['blocks at the end', lines('Alpha', 'Beta'), (who: string): RawEdit => ({ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: who }] })],
    ['rows', startWith([{ edit: 'addTable', where: 'start', content: [['A', 'B'], ['C', 'D']] }]), (who: string): RawEdit => ({ edit: 'insertTableRows', table: 'table 1', before: 2, content: [[who]] })],
    ['columns', startWith([{ edit: 'addTable', where: 'start', content: [['A', 'B'], ['C', 'D']] }]), (who: string): RawEdit => ({ edit: 'insertTableColumns', table: 'table 1', before: 2, content: [[who], ['x']] })],
    ['entries of a list', startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'One', style: { bullet: { numbers: '1.' } } }, { paragraph: 'Two', style: { bullet: { numbers: '1.' } } }] }]), (who: string): RawEdit => ({ edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ paragraph: who }] })],
  ])('E02 gives two people who add %s at one place no order by chance', (_what, start, add) => {
    const { one, other } = bothOrders(start, [add('A')], [add('B')])
    expect([one.kind, other.kind]).toEqual(['clash', 'clash'])
  })
  it.each([
    ['a paragraph', ['paragraph 2'], 'paragraph 2', ['A', 'new', 'C', 'D']],
    ['the first paragraph', ['paragraph 1'], 'paragraph 1', ['new', 'B', 'C', 'D']],
    ['the last paragraph', ['paragraph 4'], 'paragraph 4', ['A', 'B', 'C', 'new']],
    ['a paragraph and those on both sides of it', ['paragraph 1', 'paragraph 2', 'paragraph 3'], 'paragraph 2', ['new', 'D']],
    ['a paragraph and all that follow', ['paragraph 2', 'paragraph 3', 'paragraph 4'], 'paragraph 2', ['A', 'new']],
  ])('E02 finds the place after %s that somebody else deleted, in either order', (_what, gone, behind, expected) => {
    const { one, other } = bothOrders(lines('A', 'B', 'C', 'D'), [{ edit: 'deleteBlocks', blocks: gone }], [{ edit: 'insertBlocks', where: { after: behind }, blocks: [{ paragraph: 'new' }] }])
    expect([ended(one), ended(other)]).toEqual([expected, expected])
  })
  it('E02 finds that place for a block that moves, and takes it back', () => {
    const moved = bothOrders(lines('A', 'B', 'C', 'D'), [{ edit: 'deleteBlocks', blocks: ['paragraph 3'] }], [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: 'paragraph 3' } }])
    expect([ended(moved.one), ended(moved.other)]).toEqual([['B', 'A', 'D'], ['B', 'A', 'D']])
    if (moved.one.kind !== 'both') return
    moved.one.file.takeBack(moved.one.second)
    expect(linesOf(moved.one.file)).toEqual(['A', 'B', 'D'])
  })
  it('E02 says that the place is gone when what stood around it has been put in another order since', () => {
    const { one } = bothOrders(lines('A', 'B', 'C', 'D'), [{ edit: 'deleteBlocks', blocks: ['paragraph 2'] }, { edit: 'moveBlocks', blocks: ['paragraph 2'], where: 'start' }], [{ edit: 'insertBlocks', where: { after: 'paragraph 2' }, blocks: [{ paragraph: 'new' }] }])
    expect(one).toEqual({ kind: 'refused', reason: 'deleted' })
  })
  it('E02 takes rows that two people add at different places', () => {
    const start = startWith([{ edit: 'addTable', where: 'start', content: [['A'], ['B'], ['C']] }]), row = (before: number, text: string): RawEdit => ({ edit: 'insertTableRows', table: 'table 1', before, content: [[text]] })
    const { one, other } = bothOrders(start, [row(2, 'a')], [row(3, 'b')])
    expect(one.kind === 'both' && other.kind === 'both' ? [one.file, other.file].map((f) => bodyOf(f).replaceAll(/<[^>]+>/g, '')) : 'not both').toEqual(['AaBbC', 'AaBbC'])
  })
  it('E02 never leaves a table without rows, or a cell without a paragraph', () => {
    const rows = bothOrders(startWith([{ edit: 'addTable', where: 'start', content: [['A', 'B'], ['C', 'D']] }]), [{ edit: 'deleteTableRows', table: 'table 1', rows: [1] }], [{ edit: 'deleteTableRows', table: 'table 1', rows: [2] }])
    expect([rows.one, rows.other].map((m) => (m.kind === 'refused' ? m.reason : m.kind))).toEqual(['changed_since', 'changed_since'])
    const cell = bothOrders(fromXml(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p('One')}${p('Two')}</w:tc></w:tr></w:tbl>${p('After')}`), [{ edit: 'deleteBlocks', blocks: ['table 1 A1 paragraph 1'] }], [{ edit: 'deleteBlocks', blocks: ['table 1 A1 paragraph 2'] }])
    expect([cell.one, cell.other].map((m) => (m.kind === 'refused' ? m.reason : m.kind))).toEqual(['changed_since', 'changed_since'])
  })
  it('E02 keeps both notes when two people add the first footnote, with one part for them', () => {
    const { one, other } = bothOrders(lines('Alpha', 'Beta'), note('paragraph 1', 'Note A'), note('paragraph 2', 'Note B'))
    for (const met of [one, other]) {
      if (met.kind !== 'both') throw new Error(met.kind)
      const { reader } = met.file
      expect(reader.footnotes.map((id) => [...writeXml(reader.find(id) ?? { name: '', attributes: {}, children: [] }, false).matchAll(/Note [AB]/g)].join())).toEqual(['Note A', 'Note B'])
      expect(reader.part(reader.main)?.relations.filter((r) => r.type.endsWith('/footnotes'))).toHaveLength(1)
      expect(faults(met.file)).toEqual([])
    }
  })
  it.each([
    ['link', link('paragraph 1'), link('paragraph 2'), /w:hyperlink r:id=/g],
    ['style', [{ edit: 'setParagraphStyle', at: 'paragraph 1', named: 'Heading 3' }], [{ edit: 'setParagraphStyle', at: 'paragraph 2', named: 'Heading 3' }], /w:pStyle w:val="Heading3"/g],
    ['kind of list', [{ edit: 'setList', paragraphs: ['paragraph 1'], list: 'bullet' }], [{ edit: 'setList', paragraphs: ['paragraph 2'], list: 'bullet' }], /w:numId w:val=/g],
  ])('E02 lets two people use the same new %s', (_what, first, second, used) => {
    for (const met of inBothOrders(lines('Alpha', 'Beta'), first, second)) {
      if (met.kind !== 'both') throw new Error(met.kind)
      expect(bodyOf(met.file).match(used)).toHaveLength(2)
      expect(faults(met.file)).toEqual([])
    }
  })
})

describe('taking back an earlier change', () => {
  it('E08 takes back a move, and keeps what was written in the paragraph since', () => {
    const back = undoneAfter(lines('Alpha', 'Beta'), [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: 'end' }], [{ edit: 'setText', at: 'paragraph 2', text: 'UPDATED' }])
    expect(back.kind === 'undone' ? linesOf(back.file) : back.reason).toEqual(['UPDATED', 'Beta'])
  })
  it.each([
    ['a link', link('paragraph 1'), link('paragraph 2'), 'https://example.com'], ['a footnote', note('paragraph 1', 'A'), note('paragraph 2', 'B'), 'word/footnotes.xml'],
    ['a list', [{ edit: 'setList', paragraphs: ['paragraph 1'], list: 'bullet' }], [{ edit: 'setList', paragraphs: ['paragraph 2'], list: 'bullet' }], undefined],
    ['a picture', [{ edit: 'addPicture', where: { in: 'paragraph 1' }, upload: 'u_logo', description: 'Logo' }], [{ edit: 'addPicture', where: { in: 'paragraph 2' }, upload: 'u_logo', description: 'Logo' }], undefined],
  ])('E08 takes back %s, and leaves what others use of it', (_what, first, second, target) => {
    const back = undoneAfter(lines('Alpha', 'Beta'), first, second)
    if (back.kind !== 'undone') throw new Error(back.reason)
    const { reader } = back.file
    if (target !== undefined) expect(reader.part(reader.main)?.relations.filter((r) => r.target === target)).toHaveLength(1)
    expect(faults(back.file)).toEqual([])
    expect(reader.labels.size + reader.footnotes.length + (bodyOf(back.file).match(/<w:hyperlink|<w:drawing/g)?.length ?? 0)).toBe(1)
  })
  it('E08 leaves nothing behind when the last one that used it is taken back', () => {
    const start = lines('Alpha', 'Beta'), file = open(start), context = contextFrom('a'), before = file.save(), changes = [note('paragraph 1', 'A'), link('paragraph 2'), link('paragraph 1')].map((edits) => did(file, edits, context))
    for (const change of changes.reverse()) file.takeBack(change)
    expect(file.save()).toEqual(before)
  })
})

describe('moving blocks', () => {
  const moved = (start: Uint8Array, blocks: readonly string[], where: unknown): OpenDocument => { const file = open(start); did(file, [{ edit: 'moveBlocks', blocks, where }], contextFrom('m')); return file }
  it('W01 moves blocks in the order that they have in the document, also when they are named in another one', () => {
    expect(linesOf(moved(lines('Alpha', 'Beta', 'Gamma'), ['paragraph 2', 'paragraph 1'], 'end'))).toEqual(['Gamma', 'Alpha', 'Beta'])
  })
  it('W01 moves a content control with all that is in it', () => {
    const control = `<w:sdt><w:sdtPr><w:alias w:val="Box"/><w:id w:val="17"/></w:sdtPr><w:sdtContent>${p('A')}${p('B')}</w:sdtContent></w:sdt>`
    const file = moved(fromXml(`${control}${p('C')}`), ['paragraph 1', 'paragraph 2'], 'end'), body = bodyOf(file)
    expect(linesOf(file)).toEqual(['C', 'A', 'B'])
    expect(body.indexOf('<w:alias w:val="Box"/>')).toBeGreaterThan(body.indexOf('>C<'))
    expect(body.indexOf('>A<')).toBeGreaterThan(body.indexOf('<w:alias w:val="Box"/>'))
    expect(linesOf(moved(fromXml(`${control}${p('C')}`), ['paragraph 1'], { after: 'paragraph 2' }))).toEqual(['B', 'A', 'C'])
  })
  it('W01 leaves a section break where it is when its paragraph moves', () => {
    const start = startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'One' }, { paragraph: 'Two' }, { paragraph: 'Three' }] }, { edit: 'insertBreak', where: { after: 'paragraph 2' }, kind: 'section' }]), file = moved(start, ['paragraph 2'], 'end')
    expect(linesOf(file)).toEqual(['One', 'Three', 'Two'])
    expect(file.reader.sections.map((s) => s.to - s.from)).toEqual([1, 2])
  })
  it('W01 keeps a paragraph after a table that would end the text', () => {
    const file = moved(startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ table: { content: [['A']] } }, { paragraph: 'Last' }] }]), ['paragraph 1'], 'start')
    expect(linesOf(file)).toEqual(['Last', '[table]', ''])
    expect(faults(file)).toEqual([])
  })
  it('W05 gives each header its own link, also to the same page', () => {
    const start = startWith([{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'Alpha' }, { paragraph: 'Beta' }] }, { edit: 'insertBreak', where: { after: 'paragraph 1' }, kind: 'section' }, { edit: 'setSection', section: 'section 2', direction: 'landscape' }, { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: [{ text: 'site', link: 'https://example.org' }] }] }])
    const { reader } = open(start), headers = reader.paths.filter((path) => path.includes('/header'))
    expect(headers.map((path) => reader.part(path)?.relations.map((r) => r.target))).toEqual([['https://example.org'], ['https://example.org']])
    expect(checkPackage(OfficePackage.open(writeDocument(reader).bytes), OfficePackage.open(writeDocument(emptyDocument('x')).bytes))).toEqual([])
  })
})
