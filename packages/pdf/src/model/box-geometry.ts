import type { Box } from './page-space.ts'
export function rectangle(values: readonly number[]): Box | undefined {
  const [left, bottom, right, top] = values
  if (
    values.length !== 4 ||
    left === undefined ||
    bottom === undefined ||
    right === undefined ||
    top === undefined ||
    values.some((v) => !Number.isFinite(v) || Math.abs(v) > 1000000) ||
    left >= right ||
    bottom >= top
  )
    return undefined
  return { left, bottom, right, top }
}
export function boxes(physical: readonly number[], visible: readonly number[], scale: number) {
  const media = rectangle(physical)
  const crop = rectangle(visible)
  if (
    !media ||
    !crop ||
    !Number.isFinite(scale) ||
    scale <= 0 ||
    scale > 75000 ||
    crop.left < media.left ||
    crop.bottom < media.bottom ||
    crop.right > media.right ||
    crop.top > media.top
  )
    return undefined
  return { media, crop }
}
export const coordinates = ({ left, bottom, right, top }: Box) => [left, bottom, right, top]
