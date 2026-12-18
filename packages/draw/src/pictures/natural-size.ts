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
export function pixelSize(bytes: Uint8Array): { readonly width: number; readonly height: number } | undefined {
  const kind = pictureKind(bytes), big = (at: number, size: number): number => bytes.subarray(at, at + size).reduce((sum, b) => sum * 256 + b, 0), read = new Bytes(bytes)
  if (kind === 'png') return { width: big(16, 4), height: big(20, 4) }
  if (kind === 'gif') return { width: read.to(6).whole16(), height: read.whole16() }
  if (kind === 'bmp') return { width: Math.abs(read.to(18).signed32()), height: Math.abs(read.signed32()) }
  if (kind === 'tiff') { const { across, down } = tiffSize(bytes); return { width: across, height: down } }
  for (let at = 2; kind === 'jpeg' && at + 9 < bytes.length;) {
    const mark = bytes[at + 1] ?? 0
    if (bytes[at] !== 0xff) return undefined
    if (mark >= 0xc0 && mark <= 0xcf && mark !== 0xc4 && mark !== 0xc8 && mark !== 0xcc) return { width: big(at + 7, 2), height: big(at + 5, 2) }
    at += mark === 0xff ? 1 : 2 + Math.max(2, big(at + 2, 2))
  }
  return undefined
}
