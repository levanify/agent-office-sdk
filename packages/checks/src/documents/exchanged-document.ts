import { emptyDocument, writeDocument } from '@office/doc'
import { bytesOfText, OfficePackage } from '@office/ooxml'

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  wordTypes = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const names = `xmlns:w="${word}" xmlns:r="${office}"`,
  who = 'w:author="Reviewer One" w:date="2026-11-03T09:00:00Z"'
const run = (text: string, look = ''): string =>
  `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t${text.trim() === text ? '' : ' xml:space="preserve"'}>${text}</w:t></w:r>`
const paragraph = (inside: string, look = ''): string =>
  look === '' && inside === '' ? '<w:p/>' : `<w:p>${look === '' ? '' : `<w:pPr>${look}</w:pPr>`}${inside}</w:p>`
const field = (code: string, shown: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const cell = (inside: string, look = ''): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${look}</w:tcPr>${paragraph(inside)}</w:tc>`
const page = (width: number, height: number, turned = ''): string =>
  `<w:pgSz w:w="${width}" w:h="${height}"${turned}/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`
const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>'
const body = [
  paragraph(
    `<w:bookmarkStart w:id="1" w:name="Results"/>${run('Results')}<w:bookmarkEnd w:id="1"/>`,
    '<w:pStyle w:val="Heading1"/>',
  ),
  paragraph(
    `${run('See ')}<w:hyperlink r:id="rIdWeb">${run('the filing')}</w:hyperlink>${run(' and ')}${field('REF Results \\h', 'Results')}`,
  ),
  paragraph(run('Open the books'), numbered),
  paragraph(run('Close the books'), numbered),
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>${cell(run('Region'), '<w:vMerge w:val="restart"/>')}<w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>${paragraph(run('Revenue'))}</w:tc></w:tr><w:tr>${cell('', '<w:vMerge/>')}${cell(run('2025'))}${cell(run('2026'))}</w:tr><w:tr>${cell(run('North'))}${cell(run('48'))}${cell(run('57'))}</w:tr></w:tbl>`,
  paragraph(
    `${run('Growth was ')}<w:del w:id="21" ${who}><w:r><w:delText>10%</w:delText></w:r></w:del><w:ins w:id="22" ${who}>${run('12%')}</w:ins>`,
  ),
  paragraph('', `<w:sectPr><w:headerReference w:type="default" r:id="rIdHead"/>${page(11906, 16838)}</w:sectPr>`),
  paragraph(run('Closing words')),
  `<w:sectPr>${page(16838, 11906, ' w:orient="landscape"')}<w:cols w:num="2" w:space="720"/></w:sectPr>`,
].join('')
export const unknownPart = 'word/vendor/ledger.bin'
export function exchangedDocument(): Uint8Array {
  const pack = OfficePackage.open(writeDocument(emptyDocument('Exchange')).bytes),
    main = 'word/document.xml',
    put = (path: string, xml: string, type: string): void => {
      pack.setBytes(path, bytesOfText(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${xml}`), type)
    }
  put(main, `<w:document ${names}><w:body>${body}</w:body></w:document>`, `${wordTypes}.document.main+xml`)
  put(
    'word/numbering.xml',
    `<w:numbering ${names}><w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="4"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="Step %1:"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num></w:numbering>`,
    `${wordTypes}.numbering+xml`,
  )
  put('word/header1.xml', `<w:hdr ${names}>${paragraph(run('Group report'))}</w:hdr>`, `${wordTypes}.header+xml`)
  pack.setBytes(unknownPart, bytesOfText('kept as it came'), 'application/octet-stream')
  pack.setRelations(main, [
    ...pack.relations(main).filter((r) => !r.type.endsWith('/numbering')),
    { id: 'rIdNumbers', type: `${office}/numbering`, target: 'word/numbering.xml', external: false },
    { id: 'rIdHead', type: `${office}/header`, target: 'word/header1.xml', external: false },
    { id: 'rIdWeb', type: `${office}/hyperlink`, target: 'https://example.com/filing', external: true },
    { id: 'rIdVendor', type: 'https://example.com/ledger', target: unknownPart, external: false },
  ])
  return pack.save()
}
