import { two, type Codes } from './bytes.ts'

const pageSize = 512
export interface Blob {
  readonly from: number
  readonly to: number
  readonly bytes: Codes
}
export interface Pages {
  readonly pages: readonly Uint8Array[]
  readonly starts: readonly number[]
}
function pageOf(blobs: readonly Blob[], entry: number): Uint8Array {
  const page = new Uint8Array(pageSize),
    view = new DataView(page.buffer),
    places = new Map<string, number>()
  let free = pageSize - 1
  blobs.forEach(({ from, to, bytes }, i) => {
    view.setUint32(4 * i, from, true)
    view.setUint32(4 * i + 4, to, true)
    if (bytes.length === 0) return
    const key = bytes.join()
    let at = places.get(key)
    if (at === undefined) {
      at = (free - bytes.length) & ~1
      free = at
      page.set(bytes, at)
      places.set(key, at)
    }
    page[4 * (blobs.length + 1) + entry * i] = at / 2
  })
  page[pageSize - 1] = blobs.length
  return page
}
export function pagesOf(blobs: readonly Blob[], entry: number): Pages {
  const pages: Uint8Array[] = [],
    starts: number[] = []
  let waiting: Blob[] = [],
    known = new Set<string>(),
    used = 0
  const flush = (): void => {
    const [first] = waiting
    if (first === undefined) return
    pages.push(pageOf(waiting, entry))
    starts.push(first.from)
    waiting = []
    known = new Set()
    used = 0
  }
  for (const blob of blobs) {
    const key = blob.bytes.join(),
      size = known.has(key) ? 0 : blob.bytes.length + 1
    if (4 * (waiting.length + 2) + entry * (waiting.length + 1) + used + size + 1 > pageSize) flush()
    waiting.push(blob)
    used += known.has(key) ? 0 : blob.bytes.length + 1
    known.add(key)
  }
  flush()
  return { pages, starts }
}
const sizes: readonly number[] = [1, 1, 2, 4, 2, 2, 0, 3]
export function wholeCodes(codes: Codes, most: number): Codes {
  let at = 0
  while (at + 2 < codes.length) {
    const kind = (codes[at + 1] ?? 0) >> 5,
      size = kind === 6 ? 1 + (codes[at + 2] ?? 0) : (sizes[kind] ?? 0)
    if (at + 2 + size > most) break
    at += 2 + size
  }
  return codes.slice(0, at)
}
export const runBlob = (codes: Codes): Codes => {
  const kept = codes.length > 250 ? wholeCodes(codes, 250) : codes
  return kept.length === 0 ? [] : [kept.length, ...kept]
}
export function paragraphBlob(style: number, codes: Codes): Codes {
  const body = [...two(style), ...codes]
  return body.length % 2 === 1 ? [(body.length + 1) / 2, ...body] : [0, body.length / 2, ...body]
}
