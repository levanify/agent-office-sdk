import { Bytes } from './bytes.ts'
import { pictureKind } from './picture-kind.ts'
import { tiffSize } from './read-tiff.ts'

export interface NaturalSize { readonly width: number; readonly height: number; readonly across: number; readonly down: number }
const perPoint = 72, perMillimetre = 72 / 25.4
export function naturalSize(bytes: Uint8Array): NaturalSize | undefined {
  const kind = pictureKind(bytes), read = new Bytes(bytes)
  const sized = (width: number, height: number): NaturalSize | undefined => (width > 0 && height > 0 ? { width, height, across: Math.max(2, Math.round(width / 0.75)), down: Math.max(2, Math.round(height / 0.75)) } : undefined)
  if (kind === 'emf') { const [left, top, right, bottom] = [read.to(24).signed32(), read.signed32(), read.signed32(), read.signed32()]; return sized((right - left) / 100 * perMillimetre, (bottom - top) / 100 * perMillimetre) }
  if (kind === 'wmf') {
    if (read.whole32() !== 0x9ac6cdd7) return undefined
    const left = read.to(6).signed16(), top = read.signed16(), right = read.signed16(), bottom = read.signed16(), inch = Math.max(1, read.whole16())
    return sized(Math.abs(right - left) / inch * perPoint, Math.abs(bottom - top) / inch * perPoint)
  }
  if (kind !== 'tiff') return undefined
  const { across, down, dotsPerInch = 96, turn } = tiffSize(bytes), dots = dotsPerInch >= 20 && dotsPerInch <= 2_400 ? dotsPerInch : 96, size = { width: across / dots * perPoint, height: down / dots * perPoint, across, down }
  return across <= 0 || down <= 0 ? undefined : turn > 4 ? { width: size.height, height: size.width, across: down, down: across } : size
}
