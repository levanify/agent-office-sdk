import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { bytesOfText, OfficePackage } from '@office/ooxml'
import { beforeAll, describe, expect, it } from 'vitest'
import { emptyDocument } from '../file/empty-document.ts'
import { readDocument } from '../file/read-document.ts'
import { writeDocument } from '../file/write-document.ts'
import { documentPages } from './document-pages.ts'

const metafile = new Uint8Array(88), view = new DataView(metafile.buffer), kinds = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
view.setUint32(0, 1, true)
view.setUint32(40, 0x464d4520, true)
const names = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
const picturesIn = (all: readonly Instruction[]): readonly Extract<Instruction, { readonly kind: 'picture' }>[] => all.flatMap((i) => (i.kind === 'picture' ? [i] : i.kind === 'clip' || i.kind === 'group' ? picturesIn(i.inside) : []))

describe('pictures in a document', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
  function shown(inside: string): { readonly pictures: ReturnType<typeof picturesIn>; readonly notes: readonly string[] } {
    const parts = OfficePackage.open(writeDocument(emptyDocument('Made')).bytes), body = 'word/document.xml', image = 'word/media/image9.emf'
    parts.setBytes(image, metafile, 'image/x-emf')
    const id = parts.relate(body, `${kinds}/image`, image)
    parts.setBytes(body, bytesOfText(`<w:document ${names}><w:body><w:p><w:r>${inside.replace('"pic"', `"${id}"`)}</w:r></w:p></w:body></w:document>`))
    const page = documentPages(readDocument(parts.save(1), 'Made').doc, fonts).page(0)
    return { pictures: picturesIn(page?.instructions ?? []), notes: page?.notExact ?? [] }
  }
  it('D10 draws a metafile in the colours that the file asks for, and says which effect is missing', () => {
    const { pictures: [picture], notes } = shown('<w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="1" name="x"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="x"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="pic"><a:lum bright="70000" contrast="-70000"/></a:blip><a:stretch/></pic:blipFill><pic:spPr><a:effectLst><a:glow rad="63500"/></a:effectLst></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>')
    expect([picture?.frame.width, picture?.recolour]).toEqual([100, [{ kind: 'light', bright: 0.7, contrast: -0.7 }]])
    expect(notes).toEqual(['A picture with a shadow, a glow or another effect is drawn without it'])
  })
  it('P11 cuts a picture that says its crop in percent, and draws none whose crop cannot be read', () => {
    const cut = (said: string): ReturnType<typeof shown> => shown(`<w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="1" name="x"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="x"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="pic"/><a:srcRect ${said}/><a:stretch/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`)
    for (const said of ['r="50%" t="12.5%"', 'r="50000" t="12500"']) expect(cut(said).pictures.map((p) => p.crop)).toEqual([{ left: 0, top: 0.125, right: 0.5, bottom: 0 }])
    const { pictures, notes } = cut('r="half"')
    expect([pictures.length, notes.length]).toEqual([0, 1])
  })
  it('D10 shows the picture of an embedded object', () => {
    const { pictures, notes } = shown('<w:object><v:shape id="_x0000_i1025" style="width:120pt;height:60pt"><v:imagedata r:id="pic" croptop="32768f"/></v:shape><o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025"/></w:object>')
    expect(pictures.map((p) => [p.frame.width, p.frame.height, p.crop?.top])).toEqual([[120, 60, 0.5]])
    expect(notes).toEqual([])
  })
})
