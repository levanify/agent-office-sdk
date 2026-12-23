import { sizesIn } from '@office/ooxml'

const usually = { squeezed: 20, stored: 1, unpacked: 20 } as const
const ofOneCharacter = 15

export function weightOf(snapshot: Uint8Array, grows: Readonly<Record<string, number>> = {}): number {
  const sizes = sizesIn(snapshot)
  if (sizes === undefined) return snapshot.length * usually.unpacked
  return sizes.reduce(
    (sum, { name, isSqueezed, size }) => sum + size * (grows[name] ?? (isSqueezed ? usually.squeezed : usually.stored)),
    0,
  )
}
export const weightOfChange = (length: number): number => length * ofOneCharacter
