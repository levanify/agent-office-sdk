import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { madeFile, opened, partIn, put, related, written } from '../file/made-file.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { atNine, contextOf, openSheet } from '../changing/on-the-rich-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { sheetPages } from './print.ts'

const metafile = new Uint8Array(88)
new DataView(metafile.buffer).setUint32(0, 1, true)
new DataView(metafile.buffer).setUint32(40, 0x464d4520, true)
const names = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const corner = (name: string, column: number, row: number): string => `<xdr:${name}><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`
const anchored = (inside: string): string => `<xdr:wsDr ${names}><xdr:twoCellAnchor>${corner('from', 1, 1)}${corner('to', 3, 5)}${inside}<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`
const object = (shape: number): string => `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s${shape}"><v:imagedata o:relid="rId1"/><x:ClientData ObjectType="Pict"><x:Anchor>0, 0, 1, 0, 2, 0, 4, 0</x:Anchor></x:ClientData></v:shape></xml>`
const file = (drawing: string | undefined, shape?: number): Uint8Array => madeFile({
  sheets: [{ rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="9"><c r="F9"><v>1</v></c></row>', after: `${drawing === undefined ? '' : '<drawing r:id="d"/>'}${shape === undefined ? '' : '<legacyDrawing r:id="v"/>'}`, relations: `${drawing === undefined ? '' : related('d', 'drawing', '../drawings/drawing1.xml')}${shape === undefined ? '' : related('v', 'vmlDrawing', '../drawings/vmlDrawing1.vml')}` }],
  parts: {
    'xl/media/image1.emf': metafile,
    ...(drawing === undefined ? {} : { 'xl/drawings/drawing1.xml': drawing, 'xl/drawings/_rels/drawing1.xml.rels': related('rId1', 'image', '../media/image1.emf') }),
    ...(shape === undefined ? {} : { 'xl/drawings/vmlDrawing1.vml': object(shape), 'xl/drawings/_rels/vmlDrawing1.vml.rels': related('rId1', 'image', '../media/image1.emf') }),
  },
  types: '<Default Extension="emf" ContentType="image/x-emf"/>',
})
const picturesIn = (all: readonly Instruction[]): readonly Extract<Instruction, { readonly kind: 'picture' }>[] => all.flatMap((i) => (i.kind === 'picture' ? [i] : i.kind === 'clip' || i.kind === 'group' ? picturesIn(i.inside) : []))

describe('pictures on a sheet', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
  const shown = (book: Workbook): { readonly pictures: ReturnType<typeof picturesIn>; readonly notes: readonly string[] } => { const page = sheetPages(book, { fonts }).page(0); return { pictures: picturesIn(page?.instructions ?? []), notes: page?.notExact ?? [] } }
  it('D10 draws a metafile with the colours and the cut that the file asks for', () => {
    const { pictures, notes } = shown(opened(file(anchored('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"><a:grayscl/><a:alphaModFix amt="50000"/></a:blip><a:srcRect l="10000"/><a:stretch/></xdr:blipFill><xdr:spPr/></xdr:pic>')))), [picture] = pictures
    expect([picture?.recolour, picture?.opacity, picture?.crop?.left]).toEqual([[{ kind: 'grey' }], 0.5, 0.1])
    expect(notes).toEqual([])
  })
  it('D10 shows the picture of an embedded object instead of an empty frame', () => {
    const hidden = anchored('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Object 1" hidden="1"><a:extLst><a:ext uri="x"><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>'), { pictures, notes } = shown(opened(file(hidden, 1025)))
    expect([pictures.map((p) => p.media), notes]).toEqual([['xl/media/image1.emf'], []])
  })
  it('D10 shows an object that only the old drawing names, keeps it when the file is saved, and refuses to delete it', () => {
    const before = file(undefined, 1025), book = opened(before), [drawing] = book.sheets[0]?.parts.drawings ?? []
    expect(shown(book).pictures).toHaveLength(1)
    expect(openSheet(saveSnapshot(book)).request([{ edit: 'deleteShapes', shapes: [drawing?.id ?? ''] }], contextOf(), atNine)).toMatchObject({ refusal: { refused: 'not_allowed' } })
    put(book, 'A1', { typed: 2 })
    expect(partIn(written(book).bytes, 'xl/drawings/vmlDrawing1.vml')).toBe(partIn(before, 'xl/drawings/vmlDrawing1.vml'))
  })
})
