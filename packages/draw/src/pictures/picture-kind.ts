import { Bytes } from './bytes.ts'

export type PictureKind = 'png' | 'jpeg' | 'gif' | 'bmp' | 'webp' | 'tiff' | 'svg' | 'emf' | 'wmf' | 'packed'
export function pictureKind(bytes: Uint8Array): PictureKind | undefined {
  const read = new Bytes(bytes), first = read.whole32(), low = first & 0xffff
  if (first === 0x474e5089) return 'png'
  if ((first & 0xffffff) === 0xffd8ff) return 'jpeg'
  if (first === 0x38464947) return 'gif'
  if (first === 0x002a4949 || first === 0x2a004d4d) return 'tiff'
  if (first === 0x46464952 && read.to(8).whole32() === 0x50424557) return 'webp'
  if (first === 0x9ac6cdd7) return 'wmf'
  if (first === 1 && read.to(40).whole32() === 0x464d4520) return 'emf'
  if (low === 0x4d42) return 'bmp'
  if (low === 0x8b1f) return 'packed'
  if ((low === 1 || low === 2) && read.to(2).whole16() === 9) return 'wmf'
  const start = Array.from(bytes.subarray(0, 600), (n) => String.fromCharCode(n)).join('')
  return /<(svg|\?xml|!DOCTYPE svg|!--)/i.test(start) ? 'svg' : undefined
}
const types: ReadonlyMap<PictureKind, string> = new Map([['png', 'image/png'], ['jpeg', 'image/jpeg'], ['gif', 'image/gif'], ['bmp', 'image/bmp'], ['webp', 'image/webp'], ['tiff', 'image/tiff'], ['svg', 'image/svg+xml'], ['emf', 'image/x-emf'], ['wmf', 'image/x-wmf']])
export const typeOfKind = (kind: PictureKind): string => types.get(kind) ?? 'application/octet-stream'
export const canDraw = (bytes: Uint8Array | undefined): boolean => bytes !== undefined && pictureKind(bytes) !== undefined
