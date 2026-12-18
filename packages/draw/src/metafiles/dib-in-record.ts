import { Bytes } from '../pictures/bytes.ts'
import { readDib, type Allows, type Dib } from '../pictures/read-dib.ts'
import type { Gdi } from './gdi.ts'

type Four = readonly [number, number, number, number]
export interface PlacedDib { readonly dib: Dib | undefined; readonly height: number; readonly fromTop: boolean }
export function dibAt(allows: Allows, record: Bytes, places: Four, usage: number): PlacedDib | undefined {
  const [info, infoSize, bits, bitsSize] = places
  if (infoSize === 0) return undefined
  const header = record.part(info, infoSize), read = new Bytes(header), small = read.whole32() === 12, height = small ? read.to(6).whole16() : read.to(8).signed32()
  return { dib: readDib(header, allows, record.part(bits, bitsSize), usage === 1), height: Math.abs(height), fromTop: height < 0 }
}
export const fourOf = (read: Bytes): Four => [read.whole32(), read.whole32(), read.whole32(), read.whole32()]
export function stretched(gdi: Gdi, dib: Dib | undefined, [left, top, wide, high]: Four, [x, y, width, height]: Four, rule: number, more: { readonly opacity?: number; readonly keepsOpacity?: boolean } = {}): void {
  const across = wide < 0, down = high < 0
  gdi.raster(dib, [across ? left + wide : left, down ? top + high : top, Math.abs(wide), Math.abs(high)], [across ? x + width : x, down ? y + height : y, across ? -width : width, down ? -height : height], rule, more)
}
export const fromBottom = ({ height, fromTop }: PlacedDib, top: number, high: number): number => (fromTop ? top : height - top - high)
