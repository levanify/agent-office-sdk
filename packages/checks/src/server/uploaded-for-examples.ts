import { OfficePackage } from '@office/ooxml'
import { documentWith, trackedBody } from '../documents/tracked-document.ts'

const main = 'xl/workbook.xml', part = 'xl/externalLinks/externalLink1.xml', office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const bytesOf = (text: string): Uint8Array => new TextEncoder().encode(text)
export const withTrackedChanges = (): Uint8Array => documentWith(trackedBody)
export function withWhatOnlyExcelKnows(workbook: Uint8Array, link: 'direct' | 'formula' = 'formula'): Uint8Array {
  const pack = OfficePackage.open(workbook), sheet = pack.paths.find((path) => pack.text(path)?.includes('<f>B3*2</f>') === true)
  if (sheet === undefined) throw new Error('No cell can hold what only Excel knows')
  pack.setBytes(sheet, bytesOf((pack.text(sheet) ?? '').replace('<f>B3*2</f>', link === 'direct' ? '<f>[1]Plan!A1</f>' : '<f>[1]Plan!A1*2</f>').replace('<f>E4*2</f>', '<f>FDS("price",E4)</f>')))
  pack.setBytes(part, bytesOf(`<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${office}"><externalBook r:id="rId1"><sheetNames><sheetName val="Plan"/></sheetNames></externalBook></externalLink>`), 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml')
  pack.relate(part, `${office}/externalLinkPath`, 'Budget.xlsx', true)
  const id = pack.relate(main, `${office}/externalLink`, part)
  pack.setBytes(main, bytesOf((pack.text(main) ?? '').replace('</sheets>', `</sheets><externalReferences><externalReference r:id="${id}"/></externalReferences>`)))
  return pack.save()
}
