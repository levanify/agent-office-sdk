import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { bytesOfText, OfficePackage } from '@office/ooxml'
import { beforeAll, describe, expect, it } from 'vitest'
import { emptyDeck } from '../file/empty-deck.ts'
import { readDeck } from '../file/read-deck.ts'
import { writeDeck } from '../file/write-deck.ts'
import { deckPages } from './pages.ts'

const metafile = new Uint8Array(88), view = new DataView(metafile.buffer), kinds = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
view.setUint32(0, 1, true)
view.setUint32(40, 0x464d4520, true)
for (const [at, value] of [[32, 2500], [36, 2500], [72, 1000], [76, 1000], [80, 250], [84, 250]] as const) view.setInt32(at, value, true)
const names = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const object = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Object 3"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="127000" y="127000"/><a:ext cx="1270000" cy="635000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj spid="_x0000_s2050" name="Sheet" progId="Excel.Sheet.8"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>'
const filled = (fill: string): string => `<p:sp><p:nvSpPr><p:cNvPr id="5" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="pic"><a:duotone><a:srgbClr val="102030"/><a:srgbClr val="FFFFFF"/></a:duotone></a:blip>${fill}</a:blipFill></p:spPr></p:sp>`
const picturesIn = (all: readonly Instruction[]): readonly Extract<Instruction, { readonly kind: 'picture' }>[] => all.flatMap((i) => (i.kind === 'picture' ? [i] : i.kind === 'clip' || i.kind === 'group' ? picturesIn(i.inside) : []))

describe('pictures on a slide', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
  function shown(shapes: string): { readonly pictures: ReturnType<typeof picturesIn>; readonly notes: readonly string[] } {
    const parts = OfficePackage.open(writeDeck(emptyDeck('Made')).bytes), layout = parts.paths.find((p) => /slideLayout\d+\.xml$/.test(p)) ?? '', slide = 'ppt/slides/slide1.xml', old = 'ppt/drawings/vmlDrawing1.vml', image = 'ppt/media/image9.emf'
    parts.setBytes(image, metafile, 'image/x-emf')
    parts.setBytes(old, bytesOfText('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="_x0000_s2050"><v:imagedata o:relid="rId1"/></v:shape></xml>'), 'application/vnd.openxmlformats-officedocument.vmlDrawing')
    parts.relate(old, `${kinds}/image`, image)
    parts.setBytes(slide, bytesOfText(''), 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml')
    parts.relate(slide, `${kinds}/slideLayout`, layout)
    parts.relate(slide, `${kinds}/vmlDrawing`, old)
    const picture = parts.relate(slide, `${kinds}/image`, image)
    parts.setBytes(slide, bytesOfText(`<p:sld ${names}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.replace('"pic"', `"${picture}"`)}</p:spTree></p:cSld></p:sld>`))
    const at = parts.relate('ppt/presentation.xml', `${kinds}/slide`, slide), main = parts.text('ppt/presentation.xml') ?? ''
    parts.setBytes('ppt/presentation.xml', bytesOfText(main.replace(/<p:sldIdLst\/>|<p:sldIdLst>.*?<\/p:sldIdLst>/s, '').replace(/(<\/p:sldMasterIdLst>)/, `$1<p:sldIdLst><p:sldId id="300" r:id="${at}"/></p:sldIdLst>`)))
    const page = deckPages(readDeck(parts.save(1), 'Made').deck, fonts).page(0)
    return { pictures: picturesIn(page?.instructions ?? []), notes: page?.notExact ?? [] }
  }
  it('D10 shows the picture of an embedded object that only the old drawing names', () => {
    const { pictures, notes } = shown(object)
    expect(pictures.map((p) => [p.media, p.frame.width, p.frame.height])).toEqual([['ppt/media/image9.emf', 100, 50]])
    expect(notes).toEqual([])
  })
  it('D10 fills a shape with a recoloured metafile, stretched or as tiles', () => {
    const [whole] = shown(filled('<a:stretch><a:fillRect/></a:stretch>')).pictures, [tiles] = shown(filled('<a:tile tx="0" ty="0" sx="50000" sy="50000" flip="x" algn="tl"/>')).pictures
    expect([whole?.recolour, whole?.tile]).toEqual([[{ kind: 'two_tones', dark: '#102030', light: '#FFFFFF' }], undefined])
    expect([tiles?.recolour, tiles?.tile?.flip, Math.round(tiles?.tile?.frame.width ?? 0)]).toEqual([whole?.recolour, 'x', 35])
  })
  it('D05 draws very many small tiles larger, and says so', () => {
    const { pictures, notes } = shown(filled('<a:tile tx="0" ty="0" sx="1" sy="1" flip="none" algn="tl"/>')), tile = pictures[0]?.tile?.frame
    expect(200 / (tile?.width ?? 1) * (100 / (tile?.height ?? 1))).toBeLessThanOrEqual(3_000)
    expect(notes).toEqual(['A fill of very many small tiles is drawn with larger tiles'])
  })
})
