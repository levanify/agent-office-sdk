import { OpenArtifact, type RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { openSnapshot } from '../file/snapshot.ts'
import { readDocument } from '../file/read-document.ts'
import { writeDocument } from '../file/write-document.ts'
import { doc } from '../public.ts'
import { differences } from '../read/differences.ts'
import { accepted, compared, contextOf, does, editedInOffice, givenOut, madeDocument, nothingToTake, report, taken } from './made-documents.ts'
import { seen } from './seen-document.ts'
import { savedByWord, type Habits } from './word-saves.ts'

const mine = madeDocument(doc, report), gave = givenOut(mine), table = 'table 1'
const habits: Readonly<Record<string, Habits>> = { 'keeps our own parts': {}, 'drops our own parts': { ownParts: false }, 'drops our parts and our controls': { ownParts: false, controls: false }, 'keeps every name': { names: false, defaults: false } }
const changes: Readonly<Record<string, readonly RawEdit[]>> = {
  'a word': [{ edit: 'replaceText', find: 'June', replacement: 'July' }],
  'a whole paragraph': [{ edit: 'setText', at: 'paragraph 1', text: 'Revenue grew a lot in the third quarter' }],
  'bold and italic words': [{ edit: 'setTextStyle', at: 'paragraph 1', part: { find: 'second' }, style: { bold: true, italic: true } }],
  'paragraphs added': [{ edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ paragraph: 'A new paragraph here' }, { paragraph: 'New heading', named: 'Heading 2' }] }],
  'a first paragraph': [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'The first words' }] }],
  'a last paragraph': [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'The last words' }] }],
  'a table added': [{ edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ table: { content: [['a', 'b'], ['c', 'd']] } }] }],
  'a picture added': [{ edit: 'insertBlocks', where: { after: 'paragraph 1' }, blocks: [{ picture: { upload: 'u_other', description: 'Dot' } }] }],
  'a paragraph removed': [{ edit: 'deleteBlocks', blocks: ['paragraph 1'] }],
  'a paragraph moved': [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: { after: 'Outlook' } }],
  'a table moved': [{ edit: 'moveBlocks', blocks: [table], where: 'start' }],
  'a paragraph moved and changed': [{ edit: 'moveBlocks', blocks: ['paragraph 3'], where: { after: 'Outlook' } }, { edit: 'replaceText', find: '18.4%', replacement: '18.6%' }],
  'a paragraph split': [{ edit: 'splitParagraph', at: 'paragraph 1', before: 'in the' }],
  'paragraphs joined': [{ edit: 'joinParagraphs', first: 'paragraph 7' }],
  'a paragraph centred': [{ edit: 'setParagraphStyle', at: 'paragraph 1', style: { align: 'centre' } }],
  'a paragraph made a heading': [{ edit: 'setParagraphStyle', at: 'paragraph 1', named: 'Heading 2' }],
  'a cell': [{ edit: 'setTableCells', table, cells: 'B3', content: [['49.9']] }],
  'the look of a cell': [{ edit: 'setTableCells', table, cells: 'B3', style: { fill: '#FFEE00', style: { bold: true } } }],
  'a row added': [{ edit: 'insertTableRows', table, before: 3, content: [['Online', '1.0', '2.0']] }],
  'a row removed': [{ edit: 'deleteTableRows', table, rows: [3] }],
  'a column added': [{ edit: 'insertTableColumns', table, before: 3, content: [['2025b'], ['1'], ['2'], ['3']] }],
  'a column removed': [{ edit: 'deleteTableColumns', table, columns: [2] }],
  'cells merged across': [{ edit: 'mergeTableCells', table, cells: 'B3:C3', merge: true }],
  'cells merged down': [{ edit: 'mergeTableCells', table, cells: 'A2:A3', merge: true }],
  'another picture': [{ edit: 'replacePicture', picture: 'picture 1', upload: 'u_other' }],
  'the size of a picture': [{ edit: 'setPosition', shapes: ['picture 1'], width: 120 }],
  'the margins': [{ edit: 'setSection', section: 'all', margins: { left: 50 } }],
  'paper turned round': [{ edit: 'setSection', section: 'all', direction: 'landscape' }],
  'a header': [{ edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'Our header' }] }],
  'a header of the first page': [{ edit: 'setHeaderFooter', kind: 'header', pages: 'first', content: [{ paragraph: 'First header' }] }],
  'a header of even pages': [{ edit: 'setHeaderFooter', kind: 'header', pages: 'even', content: [{ paragraph: 'Even header' }] }],
  'the words of a footnote': [{ edit: 'setFootnote', footnote: 'footnote 1', text: 'Before one-off items and tax' }],
  'a footnote removed': [{ edit: 'setFootnote', footnote: 'footnote 1', text: null }],
  'a footnote added': [{ edit: 'addFootnote', at: 'paragraph 1', behind: 'grew', text: 'Another note' }],
  'the look of a named style': [{ edit: 'setNamedStyle', name: 'Heading 1', text: { colour: '#FF0000' } }],
  'a new named style': [{ edit: 'setNamedStyle', name: 'Remark', kind: 'paragraph', text: { italic: true } }, { edit: 'setParagraphStyle', at: 'paragraph 1', named: 'Remark' }],
  'a list': [{ edit: 'setList', paragraphs: ['paragraph 1'], list: 'bullet' }],
  'a page break': [{ edit: 'insertBreak', where: { after: 'paragraph 1' }, kind: 'page' }],
  'a web link': [{ edit: 'setHyperlink', at: 'paragraph 1', part: { find: 'second' }, to: 'https://example.com/x' }],
  'words beside a linked number': [{ edit: 'replaceText', find: 'million at the end', replacement: 'million dollars at the end' }],
}
describe('F11 a document that comes back from Word', () => {
  it.each(Object.entries(habits))('F11 brings nothing when nobody changed it and Word %s', (_, way) => {
    const came = savedByWord(gave, way)
    expect(checkPackage(OfficePackage.open(came))).toEqual([])
    expect(compared({ mine, gave, came })).toEqual(nothingToTake)
    expect(compared({ mine, gave, came: gave })).toEqual(nothingToTake)
  })
  it.each(Object.entries(changes))('F11 takes over %s as if it had been changed here', (_, edits) => {
    const { told, file, came } = taken(doc, mine, (bytes) => editedInOffice(doc, bytes, edits)), direct = new OpenArtifact(doc, mine), before = openSnapshot(mine)
    does(direct, edits, contextOf('d'))
    expect(differences(before, file.reader)).toEqual(differences(before, direct.reader))
    expect(seen(file.reader)).toBe(seen(readDocument(came, 'Sample').doc))
    expect({ asks: told.asks, notes: told.notes }).toEqual({ asks: [], notes: [] })
    expect(told.edits.length).toBeGreaterThan(0)
    expect(accepted(doc, mine, told.edits).save()).toEqual(file.save())
    expect(compared({ mine: file.save(), gave: writeDocument(file.reader).bytes, came, start: 'q' })).toEqual(nothingToTake)
    expect(checkPackage(OfficePackage.open(writeDocument(file.reader).bytes))).toEqual([])
  })
  it('F11 gives one edit for each place, so that a person can leave one out and keep the rest', () => {
    const { told, came } = taken(doc, mine, (bytes) => editedInOffice(doc, bytes, [
      { edit: 'replaceText', find: 'June', replacement: 'July' }, { edit: 'setTableCells', table, cells: 'B3', content: [['49.9']] }, { edit: 'setTableCells', table, cells: 'C4', content: [['99.9']] },
      { edit: 'insertTableRows', table, before: 3, content: [['Online', '1.0', '2.0']] }, { edit: 'deleteBlocks', blocks: ['paragraph 1'] }, { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'The last words' }] }, { edit: 'setSection', section: 'all', margins: { left: 50 } },
    ]))
    expect(told.edits).toHaveLength(7)
    for (const left of told.edits) {
      const file = accepted(doc, mine, told.edits.filter((e) => e !== left)), rest = compared({ mine: file.save(), gave: writeDocument(file.reader).bytes, came, start: 'q' })
      expect(rest.edits, JSON.stringify(left).slice(0, 200)).toHaveLength(1)
    }
  })
})
