import type { Bytes } from '../pictures/bytes.ts'
import { blankPixels, type Pixels } from '../pictures/pixels.ts'
import type { Dib } from '../pictures/read-dib.ts'
import { chained } from './affine.ts'
import { dibAt, fourOf, fromBottom, stretched } from './dib-in-record.ts'
import type { Gdi } from './gdi.ts'

export const pictureRecords: ReadonlySet<number> = new Set([76, 77, 78, 79, 80, 81, 114, 116])
const byMask = ({ width, height, data }: Pixels, mask: Pixels, left: number, top: number): Pixels => {
  const out = blankPixels(width, height)
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) {
    const i = (y * width + x) * 4, inside = x + left >= 0 && x + left < mask.width && y + top >= 0 && y + top < mask.height
    for (let c = 0; c < 3; c++) out.data[i + c] = data[i + c] ?? 0
    out.data[i + 3] = inside ? mask.data[((y + top) * mask.width + x + left) * 4] ?? 255 : 255
  }
  return out
}
function withMask(picture: Dib | undefined, mask: Dib | undefined, left: number, top: number): { readonly dib: Dib | undefined; readonly keepsOpacity: boolean } {
  if (picture?.kind !== 'pixels' || mask?.kind !== 'pixels') return { dib: picture, keepsOpacity: false }
  return { dib: { kind: 'pixels', pixels: byMask(picture.pixels, mask.pixels, left, top), hasOpacity: true, twoColours: false }, keepsOpacity: true }
}
export function drawEmfPicture(gdi: Gdi, type: number, r: Bytes): void {
  const four = (): readonly [number, number, number, number] => [r.signed32(), r.signed32(), r.signed32(), r.signed32()]
  r.to(24)
  if (type === 80 || type === 81) {
    const x = r.signed32(), y = r.signed32(), from = four(), places = fourOf(r), usage = r.whole32(), rule = type === 81 ? r.whole32() >>> 16 & 255 : 0xcc, width = type === 81 ? r.signed32() : from[2], height = type === 81 ? r.signed32() : from[3], found = dibAt(gdi.out.allows, r, places, usage)
    if (found === undefined) { gdi.fillBox([x, y, x + width, y + height], rule); return }
    stretched(gdi, found.dib, [from[0], fromBottom(found, from[1], from[3]), from[2], from[3]], [x, y, width, height], rule)
    return
  }
  if (type === 79) {
    const corners = [r.signed32(), r.signed32(), r.signed32(), r.signed32(), r.signed32(), r.signed32()], from = four(), usage = r.skip(28).whole32(), found = dibAt(gdi.out.allows, r, fourOf(r), usage), [x1 = 0, y1 = 0, x2 = 0, y2 = 0, x3 = 0, y3 = 0] = corners
    const world = gdi.look.world
    gdi.save()
    gdi.set({ world: chained([x2 - x1, y2 - y1, x3 - x1, y3 - y1, x1, y1], world) })
    stretched(gdi, found?.dib, from, [0, 0, 1, 1], 0xcc)
    gdi.restore(-1)
    return
  }
  const [x, y, width, height] = four(), code = r.whole32(), left = r.signed32(), top = r.signed32(), usage = r.skip(28).whole32(), found = dibAt(gdi.out.allows, r, fourOf(r), usage), rule = type === 114 || type === 116 ? 0xcc : code >>> 16 & 255
  if (type === 78) {
    const maskLeft = r.signed32(), maskTop = r.signed32(), maskUsage = r.whole32(), mask = dibAt(gdi.out.allows, r, fourOf(r), maskUsage), { dib, keepsOpacity } = withMask(found?.dib, mask?.dib, maskLeft - left, maskTop - top)
    if (found === undefined) gdi.fillBox([x, y, x + width, y + height], rule); else stretched(gdi, dib, [left, top, width, height], [x, y, width, height], rule, { keepsOpacity })
    return
  }
  const wide = type === 76 ? width : r.signed32(), high = type === 76 ? height : r.signed32()
  if (found === undefined) { if (type === 76 || type === 77) gdi.fillBox([x, y, x + width, y + height], rule); return }
  const { dib } = found
  if (type === 116 && dib?.kind === 'pixels') { const { data } = dib.pixels; for (let i = 0; i < data.length; i += 4) data[i + 3] = (data[i] ?? 0) === (code & 255) && (data[i + 1] ?? 0) === (code >> 8 & 255) && (data[i + 2] ?? 0) === (code >> 16 & 255) ? 0 : 255 }
  const seen: Dib | undefined = type === 116 && dib?.kind === 'pixels' ? { ...dib, hasOpacity: true } : dib
  stretched(gdi, seen, [left, top, wide, high], [x, y, width, height], rule, type === 114 ? { opacity: (code >>> 16 & 255) / 255, keepsOpacity: code >>> 24 === 1 } : { keepsOpacity: type === 116 })
}
