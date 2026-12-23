import { refuse } from '@office/core'
import { fromBase64, type FontFace, type Instruction, type Media } from '@office/draw'
import type { Sheet } from '../file/page-tree.ts'
import { markBox, type VisibleStamp } from '../model/watermark.ts'
import type { ImageReader } from '../model/placed-image.ts'
export function watermarkDrawing(sheet: Sheet, stamp: VisibleStamp, source: ImageReader, face?: FontFace) {
  const { asset, opacity } = stamp
  const media = new Map<string, Media>()
  if ('text' in asset) {
    const { text } = asset
    if (face === undefined || face.key.bold || face.key.italic)
      return refuse('unsupported', 'Provide a regular font for the watermark')
    const { x, y, height } = markBox(sheet, text.length * 0.6, 1)
    const glyphs = Array.from(text, (char, from) => ({
      id: face.glyphOf(char.charCodeAt(0)),
      x: x + from * height * 0.6,
      y: y + height * 0.8,
      advance: height * 0.6,
      from,
    }))
    if (glyphs.some((g) => g.id === 0)) return refuse('unsupported', 'Provide the glyphs for the watermark')
    const item: Instruction = { kind: 'glyphs', text, colour: '#000000', font: face.key, size: height, glyphs, opacity }
    return { item, media }
  }
  const picture = [...source.images.values()].find((item) => item.id === asset.image)
  if (picture === undefined) return refuse('deleted', 'The watermark picture is missing')
  const { data, pixels } = picture.asset
  const key = 'watermark-' + picture.id
  media.set(key, { bytes: fromBase64(data), type: 'image/jpeg' })
  const item: Instruction = { kind: 'picture', frame: markBox(sheet, pixels.width, pixels.height), media: key, opacity }
  return { item, media }
}
