import { isRefusal } from '@office/core'
import { fromBase64, uploadedPicture } from '@office/draw'

function checksumTable() {
  return Uint32Array.from({ length: 256 }, (_, value) => {
    for (let bit = 0; bit < 8; bit++) value = (value & 1) === 0 ? value >>> 1 : (value >>> 1) ^ 0xedb88320
    return value
  })
}

export function intactPng(image: unknown): boolean {
  if (typeof image !== 'string' || image.length > 4000000 || image.length % 4 !== 0 || !/^iVBORw0KGgo[A-Za-z0-9+/]+={0,2}$/.test(image)) return false
  const bytes = fromBase64(image)
  const picture = uploadedPicture({ upload: () => bytes }, 'preview')
  if (isRefusal(picture) || picture.type !== 'image/png') return false
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), table = checksumTable()
  let size: number | undefined, ended = false
  for (let start = 8; start + 12 <= bytes.length;) {
    const length = view.getUint32(start), end = start + 8 + length
    if (end + 4 > bytes.length) return false
    const name = String.fromCharCode(...bytes.subarray(start + 4, start + 8))
    let sum = 0xffffffff
    for (let offset = start + 4; offset < end; offset++) {
      const index = (sum ^ view.getUint8(offset)) & 255
      sum = (sum >>> 8) ^ (table[index] ?? 0)
    }
    if (((sum ^ 0xffffffff) >>> 0) !== view.getUint32(end)) return false
    if (name === 'IHDR') {
      if (start !== 8 || length !== 13) return false
    } else if (name === 'IDAT') {
      if (ended) return false
      size = (size ?? 0) + length
    } else if (name === 'IEND') {
      return size !== undefined && size > 0 && length === 0 && end + 4 === bytes.length
    } else if (size !== undefined) ended = true
    start = end + 4
  }
  return false
}
