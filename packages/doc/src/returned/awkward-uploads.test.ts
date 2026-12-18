import { OpenArtifact, type RawEdit } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { readDocument } from '../file/read-document.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { writeDocument } from '../file/write-document.ts'
import { doc } from '../public.ts'
import { shownAt } from '../read/places.ts'
import { cameBack } from './came-back.ts'
import { accepted, compared, contextOf, does, editedInOffice, givenOut, madeDocument, nothingToTake, report, taken, type Taken } from './made-documents.ts'
import { seen } from './seen-document.ts'
import { editedXml, savedByWord } from './word-saves.ts'

const rows = [['USD million', '2025'], ['Other', '1.0'], ['Other', '1.0'], ['Total', '2.0']], settling = { now: '2026-12-18T10:00:00.000Z', fresh: 'no' } as const
const twice = madeDocument(doc, [{ edit: 'insertBlocks', where: 'start', blocks: [{ paragraph: 'See the appendix.' }, { paragraph: 'Costs fell this year.' }, { paragraph: 'See the appendix.' }, { table: { content: rows, headingRows: 1 } }] }]), mine = madeDocument(doc, report)
const back = (from: Uint8Array, edits: readonly RawEdit[]): Taken => taken(doc, from, (gave) => editedInOffice(doc, gave, edits))
const sameAsUpload = ({ file, came }: Taken): void => { expect(seen(file.reader)).toBe(seen(readDocument(came, 'Sample').doc)) }
const shown = (from: Uint8Array, places: Taken['told']['twins']): readonly (string | undefined)[] => places.map((p) => shownAt(openSnapshot(from), p))

describe('F11 uploads that are awkward', () => {
  it('F11 takes over everything that was written into an empty file, and everything that was deleted', () => {
    const empty = madeDocument(doc, []), filled = back(empty, [...report.filter((e) => e.edit !== 'setText'), { edit: 'addFootnote', at: 'paragraph 1', text: 'A second note' }])
    sameAsUpload(filled)
    expect(filled.told.notes).toEqual([])
    const all = openSnapshot(mine).blocks.map((b) => b.id), emptied = taken(doc, mine, (gave) => editedXml(gave, (xml) => xml.replace(/<w:body>.*(<w:sectPr)/s, '<w:body>$1')))
    expect(emptied.file.reader.blocks.filter((b) => all.includes(b.id)).length).toBeLessThanOrEqual(1)
    expect(emptied.told.asks.map((a) => a.shownAt)).toEqual(['paragraph 11'])
  })
  it('F11 changes the right one of two things that are the same, and names them both', () => {
    const second = back(twice, [{ edit: 'setText', at: 'paragraph 3', text: 'See the last appendix.' }]), row = back(twice, [{ edit: 'setTableCells', table: 'table 1', cells: 'B3', content: [['1.5']] }])
    sameAsUpload(second)
    sameAsUpload(row)
    expect(shown(twice, second.told.twins)).toEqual(['paragraph 1', 'paragraph 3'])
    expect(shown(twice, row.told.twins)).toEqual(['table 1 row 2', 'table 1 row 3'])
    expect(back(twice, [{ edit: 'setText', at: 'paragraph 2', text: 'Costs rose.' }]).told.twins).toEqual([])
  })
  it('F11 refuses an edit for a place that somebody changed here in the meantime, and takes the rest', () => {
    const { told } = back(mine, [{ edit: 'replaceText', find: 'June', replacement: 'July' }, { edit: 'setText', at: 'paragraph 1', text: 'Revenue fell' }]), live = new OpenArtifact(doc, mine)
    does(live, [{ edit: 'setText', at: 'paragraph 1', text: 'Revenue doubled' }], contextOf('n'))
    const done = told.edits.map((e) => ('refusal' in live.accept([e], settling, {}, 'undo') ? 'refused' : 'taken'))
    expect(done.toSorted((a, b) => (a < b ? -1 : 1))).toEqual(['refused', 'taken'])
    expect(seen(live.reader)).toMatch(/Revenue doubled[^]*July/)
  })
  it('F11 takes over something that was added inside a cell', () => {
    const inside = `<w:tbl><w:tblPr><w:tblW w:w="1000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
    const added = taken(doc, mine, (gave) => editedXml(gave, (xml) => xml.replace(/(Wholesale<\/w:t><\/w:r>(?:(?!<\/w:p>).)*<\/w:p>)/s, `$1${inside}<w:p><w:r><w:t>Under it</w:t></w:r></w:p>`)))
    sameAsUpload(added)
    expect(seen(added.file.reader)).toContain('Inner')
    const changed = taken(doc, added.file.save(), (gave) => editedXml(gave, (xml) => xml.replace('>ner<', '>nermost<')))
    sameAsUpload(changed)
    expect(changed.told.edits).toHaveLength(1)
  })
  it('F11 never takes for deleted what a clean copy left out', () => {
    const tracked = madeDocument(doc, [...report, { edit: 'addComment', at: 'paragraph 1', text: 'Only for us' }]), gave = givenOut(tracked, 'clean')
    expect(compared({ mine: tracked, gave, came: savedByWord(gave) })).toEqual(nothingToTake)
    const { told, file } = taken(doc, tracked, (given) => editedInOffice(doc, given, [{ edit: 'replaceText', find: 'end of June', replacement: 'end of July' }]), undefined, 'clean')
    expect([told.edits.length, file.reader.margin.comments.length, file.reader.margin.links.length]).toEqual([1, 1, 1])
    expect(seen(file.reader)).toContain('end of July')
  })
  it('F11 takes over the colours of the theme, the numbers of a list and the words of a footer', () => {
    const theme = taken(doc, mine, (gave) => editedXml(gave, (xml) => xml.replace(/(<a:accent1>.*?val=")[0-9A-Fa-f]{6}/s, '$1AB12CD'), 'word/theme/theme1.xml')), list = taken(doc, mine, (gave) => editedXml(gave, (xml) => xml.replace('w:val="decimal"', 'w:val="lowerLetter"'), 'word/numbering.xml'))
    expect([theme.told.notes, theme.told.edits.length, OfficePackage.open(writeDocument(theme.file.reader).bytes).text('word/theme/theme1.xml')]).toEqual([[], 1, expect.stringContaining('AB12CD')])
    sameAsUpload(list)
    sameAsUpload(back(mine, [{ edit: 'setHeaderFooter', kind: 'footer', content: [{ paragraph: 'Public' }] }]))
  })
  it('F11 refuses a file that is damaged or is not a document', () => {
    const gave = givenOut(mine), ask = (came: Uint8Array): unknown => cameBack({ mine, gave, came, name: 'report.docx', now: settling.now, ids: contextOf('r').ids })
    expect(ask(gave.slice(0, gave.length / 2))).toMatchObject({ refused: 'invalid' })
    expect(ask(new Uint8Array(40))).toMatchObject({ refused: 'invalid' })
    expect(ask(editedXml(gave, (xml) => xml.slice(0, -30)))).toMatchObject({ refused: 'invalid' })
  })
  it('F11 compares a document of 6,000 paragraphs and a table of 1,000 rows in a few seconds', () => {
    const lines = (from: number): readonly unknown[] => Array.from({ length: 3000 }, (_, i) => ({ paragraph: `Sentence number ${from + i} about the ${i % 7} regions` }))
    const long = madeDocument(doc, [{ edit: 'insertBlocks', where: 'start', blocks: [...lines(0), { table: { content: Array.from({ length: 1000 }, (_, i) => [`Row ${i}`, `${i}.5`, `${i % 13}`]) } }] }, { edit: 'insertBlocks', where: 'end', blocks: lines(3000) }]), gave = givenOut(long)
    const came = savedByWord(editedInOffice(doc, gave, [{ edit: 'setText', at: 'paragraph 1500', text: 'Changed in Word' }, { edit: 'deleteBlocks', blocks: ['paragraph 20'] }, { edit: 'deleteTableRows', table: 'table 1', rows: [500] }, { edit: 'setTableCells', table: 'table 1', cells: 'B900', content: [['77']] }])), start = performance.now()
    const told = compared({ mine: long, gave, came }), took = performance.now() - start
    expect(told.edits).toHaveLength(4)
    expect(seen(accepted(doc, long, told.edits).reader)).toBe(seen(readDocument(came, 'Sample').doc))
    expect(took).toBeLessThan(15_000)
  }, 120_000)
})
