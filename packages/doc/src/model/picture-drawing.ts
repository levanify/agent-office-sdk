import { turned as matrixOf } from '@office/draw'
import { element, type Element } from '@office/ooxml'
import { namespaces } from './parts.ts'
import { emuPerPoint } from './tree.ts'

export interface PictureLook { readonly relation: string; readonly number: string; readonly name: string; readonly description: string; readonly width: number; readonly height: number; readonly turned: number }
export const emu = (points: number): number => Math.round(points * emuPerPoint)
export const standing = (width: number, height: number, turned: number): readonly [number, number] => { const aside = ((turned % 180) + 180) % 180; return aside >= 45 && aside < 135 ? [height, width] : [width, height] }
export const spill = (width: number, height: number, turned: number): Readonly<Record<'l' | 't' | 'r' | 'b', number>> => {
  const [cosine, sine] = matrixOf(turned, 0, 0), c = Math.abs(cosine), s = Math.abs(sine), [wide, tall] = standing(width, height, turned), across = emu(Math.max(0, (width * c + height * s - wide) / 2)), down = emu(Math.max(0, (width * s + height * c - tall) / 2))
  return { l: across, t: down, r: across, b: down }
}
export function inlinePicture(look: PictureLook): Element {
  const size = { cx: emu(look.width), cy: emu(look.height) }
  return element('w:drawing', {}, [element('wp:inline', { distT: 0, distB: 0, distL: 0, distR: 0 }, [
    element('wp:extent', size), element('wp:effectExtent', spill(look.width, look.height, look.turned)), element('wp:docPr', { id: look.number, name: look.name, descr: look.description }),
    element('wp:cNvGraphicFramePr', {}, [element('a:graphicFrameLocks', { 'xmlns:a': namespaces.a, noChangeAspect: '1' })]),
    element('a:graphic', { 'xmlns:a': namespaces.a }, [element('a:graphicData', { uri: namespaces.pic }, [element('pic:pic', { 'xmlns:pic': namespaces.pic }, [
      element('pic:nvPicPr', {}, [element('pic:cNvPr', { id: look.number, name: look.name, descr: look.description }), element('pic:cNvPicPr')]),
      element('pic:blipFill', {}, [element('a:blip', { 'r:embed': look.relation }), element('a:stretch', {}, [element('a:fillRect')])]),
      element('pic:spPr', {}, [element('a:xfrm', { rot: look.turned === 0 ? undefined : look.turned * 60_000 }, [element('a:off', { x: 0, y: 0 }), element('a:ext', size)]), element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')])]),
    ])])]),
  ])])
}
