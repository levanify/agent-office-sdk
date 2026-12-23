import { cosine, sine, type Matrix } from '@office/draw'
import type { Box } from './page-space.ts'
import type { Picture } from './placed-image.ts'

export type ImagePosition = {
  readonly id: string
  readonly angle: number
  readonly clip?:
    { readonly x: number; readonly y: number; readonly width: number; readonly height: number } | undefined
  readonly matrix: readonly number[]
}

const points = (value: number) => Number(value.toFixed(6)) + 0
function basis({ box, angle }: Pick<Picture, 'box' | 'angle'>) {
  const x = cosine(angle ?? 0),
    y = sine(angle ?? 0)
  return [points(box.width * x), points(-(box.width * y)), points(box.height * y), points(box.height * x)] as const
}
export function withinCrop(
  item: Pick<Picture, 'box' | 'angle'>,
  space: { readonly width: number; readonly height: number },
): boolean {
  const [a, b, c, d] = basis(item)
  const { x, y, width, height } = item.box
  const halfX = (Math.abs(a) + Math.abs(c)) / 2,
    halfY = (Math.abs(b) + Math.abs(d)) / 2
  const cx = x + width / 2,
    cy = y + height / 2
  return (
    x + width <= space.width &&
    y + height <= space.height &&
    cx >= halfX &&
    cy >= halfY &&
    cx + halfX <= space.width &&
    cy + halfY <= space.height
  )
}
export function imageMatrix(page: Box, item: Picture): Matrix {
  const [a, b, c, d] = basis(item)
  const { x, y, width, height } = item.box
  return [a, b, c, d, points(page.left + x + (width - a - c) / 2), points(page.top - y - (height + b + d) / 2)]
}
export function imageClip({ clip, asset: { pixels } }: Picture) {
  if (clip === undefined) return undefined
  return {
    x: clip.x / pixels.width,
    y: clip.y / pixels.height,
    width: clip.width / pixels.width,
    height: clip.height / pixels.height,
  }
}
export function displayed(page: Box, item: Picture, [a, b, c, d, e, f]: Matrix): ImagePosition {
  const [g, h, i, j, k, l] = imageMatrix(page, item)
  return {
    id: item.id,
    ...(item.clip === undefined ? {} : { clip: imageClip(item) }),
    angle: item.angle ?? 0,
    matrix: [
      a * g + c * h,
      b * g + d * h,
      -(a * i + c * j) + 0,
      -(b * i + d * j) + 0,
      a * (k + i) + c * (l + j) + e,
      b * (k + i) + d * (l + j) + f,
    ],
  }
}
export function imageAt(images: readonly ImagePosition[], x: number, y: number): string | undefined {
  return images.findLast(({ clip, matrix: [a, b, c, d, e, f] }) => {
    if (a === undefined || b === undefined || c === undefined || d === undefined || e === undefined || f === undefined)
      return false
    const det = a * d - b * c,
      u = ((x - e) * d - (y - f) * c) / det,
      v = ((y - f) * a - (x - e) * b) / det
    if (clip !== undefined) return u >= clip.x && v >= clip.y && u <= clip.x + clip.width && v <= clip.y + clip.height
    return u >= 0 && u <= 1 && v >= 0 && v <= 1
  })?.id
}
