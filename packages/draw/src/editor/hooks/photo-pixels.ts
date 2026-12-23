import { refuse, type Refusal } from '@office/core'
import { pictureSize } from '../../pictures/picture-size.ts'
import type { Pixels } from '../../pictures/pixels.ts'

const maxBytes = 12 * 1024 * 1024
const maxPixels = 16_000_000
const edge = 2048

export async function photoPixels(file: File): Promise<Pixels | Refusal> {
  if (file.size > maxBytes) return refuse('invalid', 'Choose an image up to 12 MiB.')
  const invalid = 'Choose a readable PNG or JPEG image.'
  try {
    const size = pictureSize(new Uint8Array(await file.arrayBuffer()))
    if (size === undefined || (size.type !== 'image/png' && size.type !== 'image/jpeg'))
      return refuse('invalid', invalid)
    if (size.across * size.down > maxPixels) return refuse('invalid', 'Choose an image up to 16 megapixels.')
    const bitmap = await createImageBitmap(file)
    try {
      const scale = Math.min(1, edge / Math.max(bitmap.width, bitmap.height))
      const width = Math.max(1, Math.round(bitmap.width * scale))
      const height = Math.max(1, Math.round(bitmap.height * scale))
      const context = new OffscreenCanvas(width, height).getContext('2d')
      if (context === null) return refuse('invalid', invalid)
      context.fillStyle = '#fff'
      context.fillRect(0, 0, width, height)
      context.drawImage(bitmap, 0, 0, width, height)
      return { width, height, data: context.getImageData(0, 0, width, height).data }
    } finally {
      bitmap.close()
    }
  } catch {
    return refuse('invalid', invalid)
  }
}
