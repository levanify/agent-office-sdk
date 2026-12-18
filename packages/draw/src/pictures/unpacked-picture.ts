import { inflated, sizeWhenInflated } from '@office/ooxml'
import { pictureKind } from './picture-kind.ts'

const most = 200_000_000
export function unpackedPicture(bytes: Uint8Array): Uint8Array | undefined {
  if (pictureKind(bytes) !== 'packed') return bytes
  const size = sizeWhenInflated(bytes)
  return size > most ? undefined : inflated(bytes, size)
}
