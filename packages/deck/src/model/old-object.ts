import { canDraw, oldPictures, type OldPicture } from '@office/draw'
import { at, child, element, everyElement, textOfBytes, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { kindOfRelation, referenceTo, relationTypes } from './relations.ts'

export interface ObjectPicture extends Pick<OldPicture, 'crop' | 'recolour'> { readonly media: string }
export function pictureOfOldObject(frame: Element, deck: DeckReader, path: string): ObjectPicture | undefined {
  const data = at(frame, 'a:graphic', 'a:graphicData'), shape = data === undefined ? undefined : everyElement(data).find((e) => e.name === 'p:oleObj')?.attributes['spid']
  for (const { type, target, external } of shape === undefined ? [] : deck.part(path)?.relations ?? []) {
    const part = external || kindOfRelation(type) !== 'vmlDrawing' ? undefined : deck.part(target), text = part?.content.kind === 'bytes' ? textOfBytes(part.content.bytes) : '', found = oldPictures(text).find((p) => p.shape === shape), media = part?.relations.find((r) => r.id === found?.relation)?.target
    if (found !== undefined && media !== undefined && canDraw(deck.media(media)?.bytes)) return { media, crop: found.crop, recolour: found.recolour }
  }
  return undefined
}
export function asPicture(frame: Element, { media, crop }: ObjectPicture): Element {
  const cut = (share: number | undefined): number | undefined => (share === undefined || share === 0 ? undefined : Math.round(share * 100_000))
  return element('p:pic', {}, [
    element('p:nvPicPr', {}, [child(child(frame, 'p:nvGraphicFramePr'), 'p:cNvPr'), element('p:cNvPicPr'), element('p:nvPr')]),
    element('p:blipFill', {}, [element('a:blip', { 'r:embed': referenceTo(relationTypes.image, media) }), element('a:srcRect', { l: cut(crop?.left), t: cut(crop?.top), r: cut(crop?.right), b: cut(crop?.bottom) }), element('a:stretch', {}, [element('a:fillRect')])]),
    element('p:spPr', {}, [element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')])]),
  ])
}
