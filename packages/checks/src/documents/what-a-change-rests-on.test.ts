import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, writeDocument, type Doc, type DocReader } from '@office/doc'
import { checkPackage, elementsOf, OfficePackage, writeXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { leftUnsaid } from './said-and-done.ts'
import { contextFrom, did, settling, type OpenDocument } from './sample-document.ts'
import { inBothOrders, linesOf, startWith, undoneAfter, type Met } from './two-authors.ts'

const lines = (...texts: readonly string[]): RawEdit => ({ edit: 'insertBlocks', where: 'start', blocks: texts.map((paragraph) => ({ paragraph })) })
const header: RawEdit = { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'H' }] }
const open = (start: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, start)
const blocksOf = (file: OpenDocument, kind: string): readonly string[] => file.reader.stories.filter((s) => s.container.name === kind).flatMap((s) => s.blocks.flatMap((b) => b.attributes['k'] ?? []))
const textsOf = (file: OpenDocument, kind: string): string => file.reader.stories.filter((s) => s.container.name === kind).map((s) => writeXml(s.container, false).replaceAll(/<[^>]+>/g, '')).join('|')
const faults = (file: OpenDocument): readonly string[] => checkPackage(OfficePackage.open(writeDocument(file.reader).bytes)).map((f) => f.kind)
const firstIn = (start: Uint8Array, kind: string): string => blocksOf(open(start), kind)[0] ?? 'nothing'
const said = (met: Met): string => (met.kind === 'refused' ? met.reason : met.kind)
const isStopped = (met: Met): boolean => met.kind !== 'both'

describe('what a change rests on', () => {
  it('E08 puts a moved block back beside its neighbours that are still there, and loses nothing', () => {
    const start = startWith([lines('A', 'B', 'C', 'D'), header]), file = open(start), context = contextFrom('a')
    const first = did(file, [{ edit: 'moveBlocks', blocks: ['paragraph 2'], where: 'end' }], context), later = did(file, [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: firstIn(start, 'w:hdr') } }], context)
    expect(file.clashes(first.touched, later.touched)).toBe(false)
    expect('refusal' in file.accept(first.undo, settling, {}, 'undo')).toBe(false)
    expect([linesOf(file), textsOf(file, 'w:hdr')]).toEqual([['B', 'C', 'D'], 'HA'])
  })
  it.each<readonly [string, readonly RawEdit[], readonly RawEdit[]]>([
    ['a paragraph', [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'New' }] }], [{ edit: 'setText', at: 'paragraph 1', text: 'B wrote this' }]],
    ['the second half of a paragraph', [{ edit: 'splitParagraph', at: 'paragraph 1', offset: 2 }], [{ edit: 'setText', at: 'paragraph 2', text: 'B wrote this' }]],
    ['a table', [{ edit: 'addTable', where: 'start', content: [['x', 'y']] }], [{ edit: 'setTableCells', table: 'table 1', cells: 'A1', content: [['B wrote this']] }]],
    ['a row', [{ edit: 'insertTableRows', table: 'table 1', before: 2, content: [['n']] }], [{ edit: 'setTableCells', table: 'table 1', cells: 'A2', content: [['B wrote this']] }]],
    ['a footnote', [{ edit: 'addFootnote', at: 'paragraph 1', text: 'Note' }], [{ edit: 'setFootnote', footnote: 'footnote 1', text: 'B wrote this' }]],
    ['a paragraph that has a comment now', [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'New' }] }], [{ edit: 'addComment', at: 'paragraph 1', text: 'B wrote this' }]],
  ])('E08 does not take back %s in which somebody else has worked since', (_what, first, second) => {
    const start = startWith([lines('Alpha', 'Beta'), { edit: 'addTable', where: 'end', content: [['1'], ['2']] }])
    expect(undoneAfter(start, first, second)).toEqual({ kind: 'refused', reason: 'changed_since' })
  })
  it('E08 does not take back a header in which somebody else has worked since', () => {
    const file = open(startWith([lines('Alpha')])), context = contextFrom('a'), first = did(file, [header], context), later = did(file, [{ edit: 'setText', at: blocksOf(file, 'w:hdr')[0] ?? '', text: 'B wrote this' }], context)
    expect(file.clashes(first.touched, later.touched)).toBe(true)
  })
  it('E02 asks again when one person replaces a header in which the other one has written', () => {
    const start = startWith([lines('Alpha'), header]), other: RawEdit = { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'new' }] }
    expect(inBothOrders(start, [other], [{ edit: 'setText', at: firstIn(start, 'w:hdr'), text: 'B wrote this' }]).map(isStopped)).toEqual([true, true])
  })
  it.each<readonly [string, RawEdit]>([
    ['removes it', { edit: 'setFootnote', footnote: 'footnote 1', text: null }], ['writes over its mark', { edit: 'setText', at: 'paragraph 1', text: 'Other' }], ['deletes its paragraph', { edit: 'deleteBlocks', blocks: ['paragraph 1'] }],
  ])('E02 asks again when one person %s, and the other one has written in that footnote', (_how, first) => {
    const start = startWith([lines('Alpha', 'Beta'), { edit: 'addFootnote', at: 'paragraph 1', text: 'Note' }])
    expect(inBothOrders(start, [first], [{ edit: 'setFootnote', footnote: 'footnote 1', text: 'B wrote this' }]).map(isStopped)).toEqual([true, true])
  })
  it.each<readonly [string, RawEdit]>([
    ['a link', { edit: 'setHyperlink', at: 'paragraph 1', to: 'https://example.com' }], ['a footnote', { edit: 'addFootnote', at: 'paragraph 1', text: 'Note' }], ['a picture', { edit: 'addPicture', where: { in: 'paragraph 1' }, upload: 'u_logo', description: 'Logo' }],
    ['a page break', { edit: 'insertBreak', where: { after: 'paragraph 1' }, kind: 'section' }], ['a comment', { edit: 'addComment', at: 'paragraph 1', text: 'Why?' }],
  ])('E02 asks again when one person moves a paragraph into the header, and the other one gives it %s, which a header cannot have or finds by its own name', (_what, second) => {
    const start = startWith([lines('Alpha', 'Beta'), header])
    const met = inBothOrders(start, [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: firstIn(start, 'w:hdr') } }], [second])
    expect(met.flatMap((m) => (m.kind === 'both' ? faults(m.file) : []))).toEqual([])
    expect(met.map(isStopped)).toEqual([true, true])
  })
  const based = (name: string, basedOn: string): RawEdit => ({ edit: 'setNamedStyle', name, basedOn })
  it('E02 refuses the second of two changes that would base styles on each other', () => {
    const start = startWith([{ edit: 'setNamedStyle', name: 'Red' }, { edit: 'setNamedStyle', name: 'Blue' }, { edit: 'setNamedStyle', name: 'Green' }])
    expect(inBothOrders(start, [based('Blue', 'Red')], [based('Red', 'Blue')]).map(isStopped)).toEqual([true, true])
    expect(inBothOrders(start, [based('Blue', 'Red')], [based('Red', 'Green'), based('Green', 'Blue')]).map(isStopped)).toEqual([true, true])
    expect(inBothOrders(start, [based('Blue', 'Red')], [based('Red', 'Green')]).map(said)).toEqual(['both', 'both'])
  })
  it('E02 refuses a style that is based on one that is not there', () => {
    const start = startWith([lines('Alpha')]), file = open(start)
    did(file, [{ edit: 'setNamedStyle', name: 'First', text: { bold: true } }], contextFrom('f'))
    const second = did(file, [based('Second', 'First')], contextFrom('g')), alone = open(start).accept(second.edits, settling)
    expect('refusal' in alone ? alone.refusal : 'taken').toMatchObject({ refused: 'changed_since', message: 'A style that "Second" needs is no longer there' })
  })
  it('E02 refuses the second of two changes that would give two styles one name', () => {
    const start = startWith([{ edit: 'setNamedStyle', name: 'Red' }, { edit: 'setNamedStyle', name: 'Blue' }]), named = (name: string): RawEdit => ({ edit: 'setNamedStyle', name, newName: 'Main' })
    expect(inBothOrders(start, [named('Red')], [named('Blue')]).map(isStopped)).toEqual([true, true])
  })
  it('E02 lets one person comment on a paragraph that the other one moves', () => {
    const start = startWith([lines('Alpha', 'Beta', 'Gamma')])
    expect(inBothOrders(start, [{ edit: 'moveBlocks', blocks: ['paragraph 3'], where: 'start' }], [{ edit: 'addComment', at: 'paragraph 3', text: 'Why?' }]).map(said)).toEqual(['both', 'both'])
  })
  it('E08 takes back two joined paragraphs, with the comment on the first one, which is empty', () => {
    const file = open(startWith([lines('', 'Beta')]))
    did(file, [{ edit: 'addComment', at: 'paragraph 1', text: 'Why?' }], contextFrom('c'))
    const before = file.save(), joined = did(file, [{ edit: 'joinParagraphs', first: 'paragraph 1' }], contextFrom('j'))
    file.takeBack(joined)
    expect(file.save()).toEqual(before)
  })
  it('E02 names the paragraph that keeps a section break when its words are deleted', () => {
    const start = startWith([lines('Alpha', 'Beta'), { edit: 'insertBreak', where: { after: 'paragraph 1' }, kind: 'section', starts: 'same page' }])
    expect(leftUnsaid(start, did(open(start), [{ edit: 'deleteBlocks', blocks: ['paragraph 1'] }], contextFrom('e')))).toEqual([])
  })
  it('E02 asks again when one person comments in a cell whose column or row the other one deletes', () => {
    const start = startWith([{ edit: 'addTable', where: 'start', content: [['A', 'B'], ['C', 'D']] }])
    for (const gone of [{ edit: 'deleteTableColumns', table: 'table 1', columns: [1] }, { edit: 'deleteTableRows', table: 'table 1', rows: [1] }]) expect(inBothOrders(start, [{ edit: 'addComment', at: 'table 1 A1 paragraph 1', text: 'Why?' }], [gone]).map(isStopped), gone.edit).toEqual([true, true])
  })
  it('E02 lets one person comment in a cell that the other one merges, because its words stay', () => {
    const start = startWith([{ edit: 'addTable', where: 'start', content: [['A', 'B'], ['C', 'D']] }])
    expect(inBothOrders(start, [{ edit: 'mergeTableCells', table: 'table 1', cells: 'A1:B2', merge: true }], [{ edit: 'addComment', at: 'table 1 B2 paragraph 1', text: 'Why?' }]).map(said)).toEqual(['both', 'both'])
  })
  it('E02 asks again in both orders when one person moves a paragraph into a footer that the other one removes', () => {
    const start = startWith([lines('Alpha', 'Beta'), { edit: 'setHeaderFooter', kind: 'footer', content: [{ paragraph: 'F' }] }]), foot = firstIn(start, 'w:ftr')
    expect(inBothOrders(start, [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: foot } }], [{ edit: 'setHeaderFooter', kind: 'footer', content: null }]).map(isStopped)).toEqual([true, true])
  })
  it('E08 does not take back a move out of a footer when the paragraph has moved on since', () => {
    const start = startWith([lines('Alpha', 'Beta'), { edit: 'addFootnote', at: 'paragraph 1', text: 'Note' }, { edit: 'setHeaderFooter', kind: 'footer', content: [{ paragraph: 'F' }] }]), foot = firstIn(start, 'w:ftr')
    const { reader } = open(start), note = elementsOf(reader.find(reader.footnotes[0] ?? reader.body.id) ?? reader.body.container)[0]?.attributes['k'] ?? ''
    expect(undoneAfter(start, [{ edit: 'moveBlocks', blocks: [foot], where: 'end' }], [{ edit: 'moveBlocks', blocks: [foot], where: { after: note } }])).toEqual({ kind: 'refused', reason: 'changed_since' })
  })
  it('F01 does not take words out of the line that stands above all footnotes, or put words into it', () => {
    const file = open(startWith([lines('Alpha'), { edit: 'addFootnote', at: 'paragraph 1', text: 'Note' }])), line = file.reader.stories.find((s) => s.container.name === 'w:footnotes')?.blocks.find((b) => b.attributes['w:type'] !== undefined), inside = line === undefined ? '' : elementsOf(line)[0]?.attributes['k'] ?? ''
    expect(inside).not.toBe('')
    for (const edit of [{ edit: 'moveBlocks', blocks: [inside], where: 'end' }, { edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: inside } }, { edit: 'setText', at: inside, text: 'Words' }]) expect('refusal' in file.request([edit], contextFrom('l'), settling), edit.edit).toBe(true)
  })
})
