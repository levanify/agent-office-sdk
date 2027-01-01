import { Result } from 'effect'
import { readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import type { FontFace } from '@office/draw'
import type { ImageReader } from '../model/placed-image.ts'
import { Thumbnail } from '../model/page-request.ts'
import type { Resolve } from '../file/objects.ts'
import type { Sheet } from '../file/page-tree.ts'
import { dimensions } from '../model/page-space.ts'
import { renderPage, type Rendition } from './render-page.ts'

interface Cached {
  readonly preview: Rendition
  readonly bytes: number
}
const maxEntries = 32,
  maxSourceBytes = 4 * 1024 * 1024

export function previews(
  pages: readonly Sheet[],
  resolve: Resolve,
  source: ImageReader,
  face?: FontFace,
  bold?: FontFace,
) {
  const cache = new Map<string, Cached>()
  let retained = 0
  return (request: Thumbnail): Rendition | Refusal => {
    const parsed = readAs(Thumbnail, request)
    if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a page and a preview size between 1 and 512 pixels')
    const { page, size } = parsed.success,
      sheet = pages[page - 1]
    if (sheet === undefined) return refuse('invalid', `Choose a page from 1 to ${pages.length}`)
    const key = `${page}/${size}`
    let entry = cache.get(key)
    if (entry === undefined) {
      const { width, height } = dimensions(sheet),
        scale = Math.min(16, size / Math.max(width, height))
      const preview = renderPage(pages, resolve, { page, scale }, source, face, bold)
      if (isRefusal(preview)) return preview
      const content = sheet.contents === undefined ? undefined : resolve(sheet.contents)
      if (isRefusal(content)) return content
      const bytes = [...preview.media.values()].reduce(
        (total, m) => total + m.bytes.byteLength,
        content?.stream?.byteLength ?? 0,
      )
      entry = { preview: frozen(preview), bytes }
      if (bytes > maxSourceBytes) return entry.preview
      retained += bytes
    } else cache.delete(key)
    cache.set(key, entry)
    for (const [oldest, item] of cache) {
      if (cache.size <= maxEntries && retained <= maxSourceBytes) break
      retained -= item.bytes
      cache.delete(oldest)
    }
    const { preview } = entry
    return {
      ...preview,
      media: new Map([...preview.media].map(([id, image]) => [id, { type: image.type, bytes: image.bytes.slice() }])),
    }
  }
}
