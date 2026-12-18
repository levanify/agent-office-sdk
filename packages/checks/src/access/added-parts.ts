import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { words } from './marked-words.ts'

const custom = 'application/vnd.openxmlformats-officedocument.custom-properties+xml', officeType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const edited = (pack: OfficePackage, path: string, change: (text: string) => string): void => { const bytes = pack.bytes(path); if (bytes !== undefined) pack.setBytes(path, bytesOfText(change(textOfBytes(bytes)))) }
function moreInChartBook(bytes: Uint8Array): Uint8Array {
  const book = OfficePackage.open(bytes), sheet = book.paths.find((p) => /worksheets\/sheet1\.xml$/.test(p)) ?? ''
  edited(book, sheet, (text) => text.replace('</sheetData>', `<row r="90"><c r="A90" t="inlineStr"><is><t>${words.chartBook.word}</t></is></c></row></sheetData>`))
  return book.save()
}
export function withMarkedParts(bytes: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(bytes)
  if (pack.bytes('docProps/core.xml') === undefined) { pack.setBytes('docProps/core.xml', bytesOfText(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"></cp:coreProperties>`), 'application/vnd.openxmlformats-package.core-properties+xml'); pack.relate('', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml') }
  edited(pack, 'docProps/core.xml', (text) => text.replace('</cp:coreProperties>', `<dc:creator>${words.property.word}</dc:creator><cp:keywords>${words.property.word}</cp:keywords></cp:coreProperties>`))
  pack.setBytes('docProps/custom.xml', bytesOfText(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="${words.custom.word}"><vt:lpwstr>${words.custom.word}</vt:lpwstr></property></Properties>`), custom)
  pack.relate('', `${officeType}/custom-properties`, 'docProps/custom.xml')
  const main = pack.paths.find((p) => ['xl/workbook.xml', 'ppt/presentation.xml', 'word/document.xml'].includes(p)) ?? '', strange = `${main.split('/')[0] ?? ''}/strange/part1.xml`
  pack.setBytes(strange, bytesOfText(`<?xml version="1.0"?><strange>${words.strangePart.word}</strange>`), 'application/xml')
  pack.relate(main, 'http://example.test/strange', strange)
  edited(pack, 'xl/sharedStrings.xml', (text) => text.replace('</sst>', `<si><t>${words.spareText.word}</t></si></sst>`))
  for (const path of pack.paths.filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))) edited(pack, path, (text) => text.replace(/(?<=id="\d+" )name="[^"]*"(?=[^<]*(?:<(?!\/p:sp>)[^<]*)*A box)/, `name="${words.shapeName.word}" descr="${words.altText.word}"`))
  for (const path of pack.paths.filter((p) => /embeddings\/.*\.xlsx$/.test(p))) { const book = pack.bytes(path); if (book !== undefined) pack.setBytes(path, moreInChartBook(book)) }
  return pack.save()
}
export function everyTextIn(bytes: Uint8Array): string {
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) return textOfBytes(bytes)
  const pack = OfficePackage.open(bytes)
  return pack.paths.map((path) => { const its = pack.bytes(path); return `${path}\n${its === undefined ? '' : everyTextIn(its)}` }).join('\n')
}
