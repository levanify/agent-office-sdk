import { OpenArtifact, type RawEdit, type Recorded } from '@office/core'
import { doc, openSnapshot, readDocument, saveSnapshot, writeDocument, type Doc, type DocReader } from '@office/doc'
import { bytesOfText, OfficePackage, textOfBytes, type Element } from '@office/ooxml'
import { contextFrom, did, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

export const vanish = '<w:vanish/>'
export const run = (text: string, look = ''): string => `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
export const p = (...inside: readonly string[]): string => `<w:p>${inside.join('')}</w:p>`
export const inRun = (inside: string, look = ''): string => `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}${inside}</w:r>`
export const mark = (kind: string, more = ''): string => `<w:fldChar w:fldCharType="${kind}"${more === '' ? '/>' : `>${more}</w:fldChar>`}`, code = (text: string): string => `<w:instrText xml:space="preserve">${text}</w:instrText>`
export const cell = (inside: string, about = ''): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${about}</w:tcPr>${inside}</w:tc>`
export const row = (cells: string, about = ''): string => `<w:tr>${about === '' ? '' : `<w:trPr>${about}</w:trPr>`}${cells}</w:tr>`
export const table = (rows: string, about = ''): string => `<w:tbl><w:tblPr>${about}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`
export const opened = (bytes: Uint8Array): OpenDocument => new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(readDocument(bytes, 'Read').doc))
export const from = (body: string): OpenDocument => opened(documentWith(body))
const request = contextFrom('r')
export const does = (file: OpenDocument, ...edits: readonly RawEdit[]): Recorded => did(file, edits, request)
export function rewritten(file: OpenDocument, path: string, change: (text: string) => string): Uint8Array {
  const pack = OfficePackage.open(writeDocument(file.reader, { copy: 'full' }).bytes), bytes = pack.bytes(path)
  if (bytes === undefined) throw new Error(`There is no ${path}`)
  const before = textOfBytes(bytes), after = change(before)
  if (before === after) throw new Error(`Nothing changed in ${path}`)
  pack.setBytes(path, bytesOfText(after))
  return pack.save()
}
export function changedIn(file: OpenDocument, block: number, change: (e: Element) => Element): OpenDocument {
  const full = openSnapshot(file.save()), id = full.blocks[block]?.id
  if (id === undefined) throw new Error('There is no such block')
  full.change(id, change)
  return new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(full))
}
export function withPart(bytes: Uint8Array, path: string, content: Uint8Array, type: string, relation: { readonly id: string; readonly kind: string }): Uint8Array {
  const pack = OfficePackage.open(bytes)
  pack.setBytes(path, content, type)
  pack.setRelations('word/document.xml', [...pack.relations('word/document.xml'), { id: relation.id, type: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${relation.kind}`, target: path, external: false }])
  return pack.save()
}
const spaces = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
export function picture(id: string, { about = 'name="Picture 1"', anchor = '' }: { readonly about?: string; readonly anchor?: string } = {}): string {
  const inside = `<wp:extent cx="1270000" cy="635000"/><wp:docPr id="5" ${about}/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="5" ${about}/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`
  return `<w:r><w:drawing ${spaces}>${anchor === '' ? `<wp:inline>${inside}</wp:inline>` : `<wp:anchor ${anchor} simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>${inside.replace('<wp:docPr', '<wp:wrapNone/><wp:docPr')}</wp:anchor>`}</w:drawing></w:r>`
}
