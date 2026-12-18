import { refuse, type Context, type Refusal } from '@office/core'

export interface NewPicture { readonly bytes: Uint8Array; readonly type: string; readonly ending: string; readonly width: number; readonly height: number; readonly turned: number }
interface Found { readonly type: string; readonly ending: string; readonly across: number; readonly down: number; readonly dots: number | undefined; readonly turned: number }
const letters = (bytes: Uint8Array, from: number, length: number): string => Array.from(bytes.subarray(from, from + length), (b) => String.fromCharCode(b)).join('')

function readPng(bytes: Uint8Array, view: DataView): Found | undefined {
  if (bytes.length < 33 || letters(bytes, 1, 3) !== 'PNG') return undefined
  let dots: number | undefined
  for (let at = 8; at + 21 < bytes.length && letters(bytes, at + 4, 4) !== 'IDAT'; at += 12 + view.getUint32(at)) if (letters(bytes, at + 4, 4) === 'pHYs' && bytes[at + 16] === 1) dots = view.getUint32(at + 8) * 0.0254
  return { type: 'image/png', ending: 'png', across: view.getUint32(16), down: view.getUint32(20), dots, turned: 0 }
}
const turns: ReadonlyMap<number, number> = new Map([[3, 180], [6, 90], [8, 270]])
function exifTurn(bytes: Uint8Array, view: DataView, start: number): number {
  const base = start + 6
  if (letters(bytes, start, 4) !== 'Exif' || base + 8 > bytes.length) return 0
  const little = letters(bytes, base, 2) === 'II', list = base + view.getUint32(base + 4, little), count = list + 2 <= bytes.length ? view.getUint16(list, little) : 0
  for (let entry = list + 2; entry < list + 2 + count * 12 && entry + 12 <= bytes.length; entry += 12) if (view.getUint16(entry, little) === 0x112) return turns.get(view.getUint16(entry + 8, little)) ?? 0
  return 0
}
function readJpeg(bytes: Uint8Array, view: DataView): Found | undefined {
  if (bytes.length < 4 || view.getUint16(0) !== 0xffd8) return undefined
  let dots: number | undefined, turned = 0, at = 2
  while (at + 9 < bytes.length && bytes[at] === 0xff) {
    const mark = bytes[at + 1] ?? 0, length = view.getUint16(at + 2)
    if (mark === 0xff) { at++; continue }
    if (mark === 0xe0 && letters(bytes, at + 4, 4) === 'JFIF' && at + 14 < bytes.length) dots = bytes[at + 11] === 1 ? view.getUint16(at + 12) : bytes[at + 11] === 2 ? view.getUint16(at + 12) * 2.54 : undefined
    if (mark === 0xe1) turned = exifTurn(bytes, view, at + 4)
    if (mark >= 0xc0 && mark <= 0xcf && mark !== 0xc4 && mark !== 0xc8 && mark !== 0xcc) return { type: 'image/jpeg', ending: 'jpeg', across: view.getUint16(at + 7), down: view.getUint16(at + 5), dots, turned }
    if (length < 2) return undefined
    at += 2 + length
  }
  return undefined
}
const readGif = (bytes: Uint8Array, view: DataView): Found | undefined => (bytes.length > 12 && letters(bytes, 0, 4) === 'GIF8' ? { type: 'image/gif', ending: 'gif', across: view.getUint16(6, true), down: view.getUint16(8, true), dots: undefined, turned: 0 } : undefined)

export function uploadedPicture(context: Pick<Context, 'upload'>, id: string): NewPicture | Refusal<'invalid'> {
  const file = context.upload(id)
  if (file === undefined) return refuse('invalid', `There is no upload "${id}". Upload the picture first`)
  if (file.bytes.length > 50 * 1024 * 1024) return refuse('invalid', 'That picture is larger than 50 MB')
  const { bytes } = file, view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), read = readPng(bytes, view) ?? readJpeg(bytes, view) ?? readGif(bytes, view)
  if (read === undefined || read.across === 0 || read.down === 0) return refuse('invalid', 'That file is not a PNG, JPEG or GIF picture. Save it as one of those first')
  if (read.across * read.down > 200_000_000) return refuse('invalid', 'That picture has more than 200 million dots')
  const dots = read.dots !== undefined && read.dots >= 20 && read.dots <= 2_400 ? read.dots : 96
  return { bytes, type: read.type, ending: read.ending, width: (read.across * 72) / dots, height: (read.down * 72) / dots, turned: read.turned }
}
