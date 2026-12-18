import { doc } from '@office/doc'
import { sampleDocument } from './sample-document.ts'
import { markedDocument } from './still-true.ts'
import { trackedDocument } from './tracked-document.ts'

export const startsOfOne = (): readonly Uint8Array[] => [sampleDocument(), trackedDocument(), doc.empty('Empty'), markedDocument()]
export const startsOfTwo = (): readonly Uint8Array[] => [sampleDocument(), trackedDocument(), doc.empty('Empty')]
export function startOf(starts: readonly Uint8Array[], seed: number): Uint8Array {
  const start = starts[seed % starts.length]
  if (start === undefined) throw new Error(`There is no document for chain ${seed}`)
  return start
}
