import { bytesOfText, OfficePackage } from '@office/ooxml'
import { emptyDocument, readDocument, saveSnapshot, writeDocument } from '@office/doc'

const main = 'word/document.xml', by = (who: string, id: number): string => `w:id="${id}" w:author="${who}" w:date="2026-11-0${who.length}T09:00:00Z"`
const run = (text: string, look = ''): string => `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`, gone = (text: string): string => `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`
const cell = (inside: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${inside}</w:p></w:tc>`
export const trackedBody = [
  `<w:p>${run('Revenue grew ')}<w:del ${by('Ann', 1)}>${gone('10%')}</w:del><w:ins ${by('Ann', 2)}>${run('12%')}</w:ins>${run(' this year.')}</w:p>`,
  `<w:p><w:pPr><w:rPr><w:del ${by('Ben R', 3)}/></w:rPr></w:pPr>${run('First half. ')}</w:p>`, `<w:p>${run('Second half.')}</w:p>`,
  `<w:p><w:pPr><w:rPr><w:ins ${by('Ben R', 4)}/></w:rPr></w:pPr><w:ins ${by('Ben R', 5)}>${run('A new paragraph.')}</w:ins></w:p>`,
  `<w:p>${run('Bold now', `<w:b/><w:rPrChange ${by('Ann', 6)}><w:rPr><w:i/></w:rPr></w:rPrChange>`)}</w:p>`,
  `<w:p><w:moveFromRangeStart w:id="7" w:author="Ann" w:date="2026-11-03T09:00:00Z" w:name="move1"/><w:moveFrom ${by('Ann', 8)}>${run('Moved words')}</w:moveFrom><w:moveFromRangeEnd w:id="7"/>${run(' before.')}</w:p>`,
  `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(run('A'))}${cell(run('B'))}</w:tr><w:tr><w:trPr><w:ins ${by('Ben R', 9)}/></w:trPr>${cell(`<w:ins ${by('Ben R', 10)}>${run('New')}</w:ins>`)}${cell('')}</w:tr></w:tbl>`,
  `<w:p>${run('After: ')}<w:moveToRangeStart w:id="11" w:author="Ann" w:date="2026-11-03T09:00:00Z" w:name="move1"/><w:moveTo ${by('Ann', 12)}>${run('Moved words')}</w:moveTo><w:moveToRangeEnd w:id="11"/></w:p>`,
].join('')
export function documentWith(body: string): Uint8Array {
  const pack = OfficePackage.open(writeDocument(emptyDocument('Tracked')).bytes)
  pack.setBytes(main, bytesOfText(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`))
  return pack.save()
}
export const trackedDocument = (): Uint8Array => saveSnapshot(readDocument(documentWith(trackedBody), 'Tracked').doc)
