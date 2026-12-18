import { describe, expect, it } from 'vitest'
import { readDocument } from '../file/read-document.ts'
import { writeDocument } from '../file/write-document.ts'
import { doc } from '../public.ts'
import { compared, editedInOffice, madeDocument, nothingToTake, report, taken, type OpenDocument } from './made-documents.ts'
import { seen } from './seen-document.ts'
import { editedXml } from './word-saves.ts'

const mine = madeDocument(doc, report), words = 'Revenue grew in the second quarter', plain = `<w:r><w:t>${words}</w:t></w:r>`
const by = (id: number): string => `w:id="${id}" w:author="Jo Word" w:date="2026-12-19T09:00:00Z"`
const gone = (text: string): string => `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`, run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const first = (to: string) => (xml: string): string => xml.replace(plain, to)
const tracked: Readonly<Record<string, readonly [(xml: string) => string, RegExp]>> = {
  'a word replaced': [first(`${run('Revenue ')}<w:del ${by(901)}>${gone('grew')}</w:del><w:ins ${by(902)}>${run('rose')}</w:ins>${run(' in the second quarter')}`), /deleted by Jo Word}grew[^]*added by Jo Word}rose/],
  'a paragraph added': [(xml) => xml.replace('<w:body>', `<w:body><w:p><w:pPr><w:rPr><w:ins ${by(903)}/></w:rPr></w:pPr><w:ins ${by(904)}>${run('Brand new tracked words')}</w:ins></w:p>`), /added Jo Word [^]*added by Jo Word}Brand new/],
  'a paragraph removed': [first(`<w:pPr><w:rPr><w:del ${by(905)}/></w:rPr></w:pPr><w:del ${by(906)}>${gone(words)}</w:del>`), /deleted Jo Word [^]*deleted by Jo Word}Revenue/],
  'a row added': [(xml) => xml.replace('<w:trPr><w:cantSplit/></w:trPr>', `<w:trPr><w:cantSplit/><w:ins ${by(907)}/></w:trPr>`), /row false Jo Word/],
}
describe('T15 changes that Word tracked', () => {
  it.each(Object.entries(tracked))('T15 takes over %s as a change of the person who made it, and does not accept it', (_, [change, shows]) => {
    const { told, file, came } = taken(doc, mine, (gave) => editedXml(gave, change))
    expect(seen(file.reader)).toMatch(shows)
    expect(seen(file.reader)).toBe(seen(readDocument(came, 'Sample').doc))
    expect([told.asks, told.notes]).toEqual([[], []])
    expect(compared({ mine: file.save(), gave: writeDocument(file.reader).bytes, came, start: 'q' }).edits).toEqual([])
  })
  it('T15 keeps who changed the look of words and of a paragraph', () => {
    const { file } = taken(doc, mine, (gave) => editedXml(gave, first(`<w:pPr><w:jc w:val="center"/><w:pPrChange ${by(908)}><w:pPr/></w:pPrChange></w:pPr><w:r><w:rPr><w:b/><w:rPrChange ${by(909)}><w:rPr/></w:rPrChange></w:rPr><w:t>${words}</w:t></w:r>`))), saved = JSON.stringify(file.reader.blocks[0]?.element)
    expect(saved).toMatch(/w:pPrChange[^]*Jo Word[^]*w:rPrChange[^]*Jo Word/)
  })
  it('T15 takes a tracked move over as a deletion and an insertion by that person, and says so', () => {
    const { told, file } = taken(doc, mine, (gave) => editedXml(gave, (xml) => {
      const left = first(`<w:pPr><w:rPr><w:moveFrom ${by(910)}/></w:rPr></w:pPr><w:moveFromRangeStart w:name="move1" ${by(911)}/><w:moveFrom ${by(912)}>${run(words)}</w:moveFrom><w:moveFromRangeEnd w:id="911"/>`)(xml), end = left.lastIndexOf('<w:sectPr')
      return `${left.slice(0, end)}<w:p><w:pPr><w:rPr><w:moveTo ${by(913)}/></w:rPr></w:pPr><w:moveToRangeStart w:name="move1" ${by(914)}/><w:moveTo ${by(915)}>${run(words)}</w:moveTo><w:moveToRangeEnd w:id="914"/></w:p>${left.slice(end)}`
    }))
    expect(seen(file.reader)).toMatch(/deleted by Jo Word}Revenue[^]*added by Jo Word}Revenue/)
    expect(told.notes).toEqual([expect.stringContaining('A move that Word tracks')])
  })
  it('T15 leaves changes that are still open here alone when a clean copy of them comes back, and says what it could not place', () => {
    const open = taken(doc, mine, (gave) => editedXml(gave, (xml) => xml.replace(plain, `<w:pPr><w:rPr><w:del ${by(916)}/></w:rPr></w:pPr>${run('Revenue ')}<w:del ${by(917)}>${gone('grew')}</w:del><w:ins ${by(918)}>${run('rose')}</w:ins>`))).file.save(), text = (file: OpenDocument): string => seen(file.reader)
    const untouched = taken(doc, open, (gave) => gave, {}, 'clean'), below = taken(doc, open, (gave) => editedInOffice(doc, gave, [{ edit: 'replaceText', find: 'end of June', replacement: 'end of July' }]), {}, 'clean'), across = taken(doc, open, (gave) => editedXml(gave, (xml) => xml.replace('Revenue', 'Income')), {}, 'clean')
    expect(untouched.told).toEqual(nothingToTake)
    for (const { file } of [untouched, below, across]) expect(text(file)).toMatch(/deleted by Jo Word}grew[^]*added by Jo Word}rose/)
    expect(text(below.file)).toContain('end of July')
    expect(across.told.notes).toEqual([expect.stringContaining('was not taken over')])
  })
})
