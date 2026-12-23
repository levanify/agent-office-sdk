import { cosine, sine, matrixOf, type Frame } from '@office/draw'
import { paletteOf, type Ink } from './colour.ts'
import { chainOf, type Surroundings } from './inherit.ts'
import type { Element } from '@office/ooxml'
import { pictureTreatments, type PictureTreatments } from './picture-effects.ts'
import { around, outline, type ShapePosition } from './position.ts'
import { effectsOf, lineOf } from './read-look.ts'

export interface PictureAppearance extends PictureTreatments {
  readonly bounds: Frame
  readonly shadow?: Ink & { readonly blur: number; readonly distance: number; readonly angle: number }
  readonly border?: Ink & { readonly width: number }
}
function box(frame: ShapePosition, extra: number, x = 0, y = 0): Frame {
  const shape = outline(frame)
  return {
    x: shape.x - extra + x,
    y: shape.y - extra + y,
    width: shape.width + 2 * extra,
    height: shape.height + 2 * extra,
  }
}
export function pictureAppearance(shape: Element, near: Surroundings, frame: ShapePosition): PictureAppearance {
  const palette = paletteOf(near),
    chain = chainOf(near, shape)
  const line = lineOf(chain, near, palette),
    border = (line?.width ?? 0) / 2
  const { shadow } = effectsOf(chain, near, palette),
    treatments = pictureTreatments(shape, palette)
  const frames = [box(frame, border + (treatments.glow?.radius ?? 0))]
  const [a, b, c, d] = matrixOf(frame)
  if (shadow !== undefined) {
    const x = shadow.distance * cosine(shadow.angle),
      y = shadow.distance * sine(shadow.angle)
    frames.push(
      box(frame, border + shadow.blur / 2, shadow.turns ? a * x + c * y : x, shadow.turns ? b * x + d * y : y),
    )
  }
  const mirror = treatments.reflection
  if (mirror !== undefined) {
    const height = frame.height * mirror.length
    const distance = (frame.height + height) / 2 + mirror.distance
    frames.push(box({ ...frame, height, y: frame.y + (frame.height - height) / 2 }, 0, c * distance, d * distance))
  }
  return {
    ...treatments,
    bounds: around(frames),
    ...(shadow === undefined
      ? {}
      : { shadow: { ...shadow.ink, blur: shadow.blur, distance: shadow.distance, angle: shadow.angle } }),
    ...(line === undefined ? {} : { border: { ...line.ink, width: line.width } }),
  }
}
