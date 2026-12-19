import { isRefusal, type Role } from '@office/core'
import { pageAsSvg, type Pages } from '@office/draw'
import { joinedTypes, registryOf, Workbench, type Painter, type TaskName } from '@office/server'
import { describe, expect, it } from 'vitest'
import { madeFile, related, typed } from '../../../sheet/src/file/made-file.ts'
import { documentWith } from '../documents/tracked-document.ts'
import { p, picture, run, withPart } from '../documents/document-xml.ts'
import { fontFolder } from './office-with-real-files.ts'

const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0)), secretPart = 'SECRET.png'
const anchor = '<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1270000" cy="1270000"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="m"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
const files: readonly (readonly [string, string, Uint8Array])[] = [
  ['document', 'a.docx', withPart(documentWith(p(run('Text'), picture('rIdPic'))), `word/media/${secretPart}`, png, 'image/png', { id: 'rIdPic', kind: 'image' })],
  ['spreadsheet', 'a.xlsx', madeFile({
    sheets: [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row>', after: '<drawing r:id="d"/>', relations: related('d', 'drawing', '../drawings/drawing1.xml') }], types: typed('xl/drawings/drawing1.xml', 'drawing'),
    parts: { 'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchor}</xdr:wsDr>`, 'xl/drawings/_rels/drawing1.xml.rels': related('m', 'image', `../media/${secretPart}`), [`xl/media/${secretPart}`]: png },
  })],
]

describe('pages that the server draws', () => {
  it.each(files)('P11 P08 draws the pages of a %s from what the person who asks may see, whatever somebody else asked for before', async (type, name, bytes) => {
    const handed: string[] = [], keep = (pages: Pages): void => { handed.push(Array.from({ length: pages.count }, (_, i) => { const page = pages.page(i); return page === undefined ? '' : `${JSON.stringify(page)}${page.instructions.length === 0 ? '' : pageAsSvg(page)}` }).join('')) }
    const nothing = { bytes: new Uint8Array(), notExact: [] }, painter: Painter = { picture: async (pages) => { keep(pages); return nothing }, pdf: async (pages) => { keep(pages); return nothing }, forChat: async (pages) => { keep(pages); return { drawing: '', notExact: [] } } }
    const types = registryOf(await joinedTypes(fontFolder)), read = types.get(type)?.readOffice(bytes, name), bench = new Workbench(types, painter, (problem) => { throw problem })
    if (read === undefined || isRefusal(read)) throw new Error('The file cannot be read')
    const of = { name: 'one', title: 'One', type, from: 1, revision: 1, snapshot: read.snapshot, changes: [] }, tells = async (task: TaskName, role: Role): Promise<readonly [string, Role, boolean, boolean]> => {
      handed.length = 0
      const done = await (task === 'pdf' ? bench.carryOut({ name: 'pdf', takes: { of, place: undefined, role } }) : task === 'view' ? bench.carryOut({ name: 'view', takes: { of, place: undefined, role } }) : bench.carryOut({ name: 'picture', takes: { of, place: undefined, index: 0, role } }))
      return [task, role, isRefusal(done), handed.join('').includes(secretPart)]
    }
    const seen: (readonly [string, Role, boolean, boolean])[] = []
    for (const task of ['picture', 'pdf', ...(type === 'spreadsheet' ? ['view' as const] : [])] as const) for (const role of ['editor', 'viewer', 'commenter', 'editor'] as const) seen.push(await tells(task, role))
    expect(seen.filter(([, role, refused, told]) => refused || told !== (role === 'editor'))).toEqual([])
  })
})
