import { inflateSync } from 'node:zlib'
import { refuse, type Refusal } from '@office/core'
import { pictureKind } from '@office/draw'

const mostBytes = 400_000_000
function pixelsPackedIn(bytes: Uint8Array): Uint8Array | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength),
    parts: Uint8Array[] = []
  for (let at = 8; at + 12 <= bytes.length;) {
    const name = String.fromCharCode(...bytes.subarray(at + 4, at + 8)),
      end = at + 12 + view.getUint32(at)
    if (end > bytes.length) return undefined
    if (name === 'IDAT') parts.push(bytes.subarray(at + 8, end - 4))
    if (name === 'IEND') return Buffer.concat(parts)
    at = end
  }
  return undefined
}
const says = 'The pixels of this picture are damaged'
export function faultOfPng(bytes: Uint8Array, most = mostBytes): Refusal | undefined {
  if (pictureKind(bytes) !== 'png') return undefined
  const packed = pixelsPackedIn(bytes)
  if (packed === undefined) return refuse('invalid', says)
  try {
    return inflateSync(packed, { maxOutputLength: most }).length === 0 ? refuse('invalid', says) : undefined
  } catch (error) {
    if (error instanceof RangeError) return undefined
    return refuse('invalid', says)
  }
}
