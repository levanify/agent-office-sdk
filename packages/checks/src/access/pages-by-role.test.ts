import { isRefusal, type Role } from '@office/core'
import type { Pages } from '@office/draw'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { joinedTypes, registryOf, Workbench, type Painter, type Registry, type TaskName } from '@office/server'
import { describe, expect, it } from 'vitest'
import { documentWith } from '../documents/tracked-document.ts'
import { p, picture, run, withPart } from '../documents/document-xml.ts'
import { fontFolder } from './office-with-real-files.ts'

const png = Uint8Array.from(
    atob(
      'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
    ),
    (c) => c.charCodeAt(0),
  ),
  secretPart = 'SECRET.png'
const anchor =
  '<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1270000" cy="1270000"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="m"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
const image = { id: 'rIdPic', kind: 'image' },
  drawingType = 'application/vnd.openxmlformats-officedocument.drawing+xml',
  spaces =
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
function workbookWithPicture(empty: Uint8Array): Uint8Array {
  const pack = OfficePackage.open(empty),
    kinds = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    sheet = pack.paths.find((path) => /^xl\/worksheets\/[^/]+\.xml$/.test(path)) ?? '',
    at = 'xl/drawings/drawing1.xml',
    part = `xl/media/${secretPart}`
  pack.setBytes(part, png, 'image/png')
  pack.setBytes(at, bytesOfText(`<xdr:wsDr ${spaces}>${anchor}</xdr:wsDr>`), drawingType)
  pack.setRelations(at, [{ id: 'm', type: `${kinds}/image`, target: part, external: false }])
  pack.setRelations(sheet, [
    ...pack.relations(sheet),
    { id: 'rIdD', type: `${kinds}/drawing`, target: at, external: false },
  ])
  pack.setBytes(
    sheet,
    bytesOfText(
      textOfBytes(pack.bytes(sheet) ?? new Uint8Array()).replace(
        '</worksheet>',
        '<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdD"/></worksheet>',
      ),
    ),
  )
  return pack.save()
}
const files: readonly (readonly [string, string, (types: Registry) => Uint8Array])[] = [
  [
    'document',
    'a.docx',
    () =>
      withPart(documentWith(p(run('Text'), picture('rIdPic'))), `word/media/${secretPart}`, png, 'image/png', image),
  ],
  [
    'spreadsheet',
    'a.xlsx',
    (types) => {
      const its = types.get('spreadsheet'),
        made = its
          ?.open(its.empty('One'))
          .writeOffice({ copy: 'full', format: 'office', place: undefined, title: 'One' })
      if (made === undefined || isRefusal(made)) throw new Error('No workbook was made')
      return workbookWithPicture(made.bytes)
    },
  ],
]

describe('pages that the server draws', () => {
  const drawn = async (
    wanted: string,
    asking: readonly Role[],
  ): Promise<readonly (readonly [string, Role, boolean, boolean])[]> => {
    const found = files.find(([type]) => type === wanted)
    if (found === undefined) throw new Error('There is no file for a ' + wanted)
    const [type, name, made] = found
    const handed: string[] = [],
      keep = (pages: Pages): void => {
        handed.push(JSON.stringify(Array.from({ length: pages.count }, (_, i) => pages.page(i))))
      }
    const nothing = { bytes: new Uint8Array(), notExact: [] },
      painter: Painter = {
        picture: async (pages) => {
          keep(pages)
          return nothing
        },
        pdf: async (pages) => {
          keep(pages)
          return nothing
        },
        forChat: async (pages) => {
          keep(pages)
          return { drawing: '', notExact: [] }
        },
      }
    const types = registryOf(await joinedTypes(fontFolder)),
      read = types.get(type)?.readOffice(made(types), name),
      bench = new Workbench(types, painter, (problem) => {
        throw problem
      })
    if (read === undefined || isRefusal(read)) throw new Error('The file cannot be read')
    const of = { name: 'one', title: 'One', type, from: 1, revision: 1, snapshot: read.snapshot, changes: [] },
      tells = async (task: TaskName, role: Role): Promise<readonly [string, Role, boolean, boolean]> => {
        handed.length = 0
        const done = await (task === 'pdf'
          ? bench.carryOut({
              name: 'pdf',
              takes: { of, place: undefined, role, made: new Date(0), now: '2026-12-23T16:00:00' },
            })
          : task === 'view'
            ? bench.carryOut({ name: 'view', takes: { of, place: undefined, role } })
            : bench.carryOut({
                name: 'picture',
                takes: { of, place: undefined, index: 0, role, now: '2026-12-23T16:00:00' },
              }))
        return [task, role, isRefusal(done), handed.join('').includes(secretPart)]
      }
    const seen: (readonly [string, Role, boolean, boolean])[] = []
    for (const task of ['picture', 'pdf', ...(type === 'spreadsheet' ? ['view' as const] : [])] as const)
      for (const role of asking) seen.push(await tells(task, role))
    return seen.filter(([, role, refused, told]) => refused || told !== (role === 'editor'))
  }
  it.each(files)(
    'P11 P08 draws the pages of a %s from what the person who asks may see, whatever somebody else asked for before',
    async (type) => {
      expect(await drawn(type, ['editor', 'viewer', 'commenter', 'editor'])).toEqual([])
    },
  )
  it('P11 P08 draws a document and a spreadsheet for a viewer first, and in full for the editor who asks next [cap:WORK-H1] [cap:SH-80]', async () => {
    expect(await drawn('document', ['viewer', 'editor', 'commenter'])).toEqual([])
    expect(await drawn('spreadsheet', ['viewer', 'editor', 'commenter'])).toEqual([])
  })
})
