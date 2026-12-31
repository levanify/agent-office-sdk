import { Effect } from 'effect'
import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Pages } from '@office/draw'
import { packFiles, type PackedFile } from '@office/ooxml'

interface Rendered {
  readonly bytes: Uint8Array
  readonly notExact: readonly string[]
}

export const slideImages = Effect.fn('slideImages')(function* (
  pages: Pages,
  format: 'png' | 'jpeg',
  render: (index: number) => Effect.Effect<Rendered | Refusal>,
): Effect.fn.Return<Rendered | Refusal> {
  if (pages.count > 32) return refuse('invalid', 'Select at most 32 slides for an image archive')
  const files: PackedFile[] = [],
    warnings = new Set<string>()
  let total = 0
  for (let i = 0; i < pages.count; i++) {
    const number = pages.page(i)?.sourceNumber
    if (number === undefined) return refuse('unsupported', 'The renderer could not identify a slide in the selection')
    const image = yield* render(i)
    if (isRefusal(image)) return image
    total += image.bytes.length
    if (total > 48 * 1024 * 1024)
      return refuse('invalid', 'The archive exceeds 48 MiB. Choose fewer slides or reduce the image width')
    files.push({ path: `slide-${number}.${format}`, bytes: image.bytes, squeeze: false })
    for (const note of image.notExact) warnings.add(note)
  }
  return { bytes: packFiles(files), notExact: [...warnings] }
})
