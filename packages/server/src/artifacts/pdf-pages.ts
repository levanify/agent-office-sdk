import { inflateSync } from 'node:zlib'
import { isRefusal, refuse, type Refusal } from '@office/core'

const mostUnpacked = 64 * 1024 * 1024, mostInOneList = 1024 * 1024
const unknown = (): Refusal => refuse('unsupported', 'We cannot count the pages of this PDF. It may be locked with a password or damaged')
const numberAfter = (text: string, name: string): number | undefined => { const found = new RegExp(`/${name}\\s+(\\d+)(?!\\d|\\s+\\d+\\s+R)`).exec(text)?.[1]; return found === undefined ? undefined : Number(found) }
const objectAfter = (text: string, name: string): number | undefined => { const found = new RegExp(`/${name}\\s+(\\d+)\\s+\\d+\\s+R`).exec(text)?.[1]; return found === undefined ? undefined : Number(found) }

interface Unpacked { readonly objects: ReadonlyMap<number, string>; readonly size: number }
function unpackedObjects(dictionary: string, bytes: Uint8Array, most: number): Unpacked | Refusal {
  const count = numberAfter(dictionary, 'N'), first = numberAfter(dictionary, 'First')
  if (count === undefined || first === undefined || first > mostInOneList || /\/(?:DecodeParms|DP)\b/.test(dictionary)) return unknown()
  try {
    const text = Buffer.from(/\/FlateDecode\b/.test(dictionary) ? inflateSync(bytes, { maxOutputLength: most }) : bytes).toString('latin1'), head = text.slice(0, first).trim().split(/\s+/).map(Number)
    return { size: text.length, objects: new Map(Array.from({ length: Math.min(count, Math.ceil(head.length / 2)) }, (_, i): [number, string] => { const next = head[i * 2 + 3]; return [head[i * 2] ?? -1, text.slice(first + (head[i * 2 + 1] ?? 0), next === undefined ? undefined : first + next)] })) }
  } catch { return refuse('unsupported', 'A part of this PDF cannot be unpacked') }
}
export const isPdf = (bytes: Uint8Array): boolean => Buffer.from(bytes.subarray(0, 1024)).toString('latin1').includes('%PDF-')

export function pagesOfPdf(bytes: Uint8Array): number | Refusal {
  const text = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.length).toString('latin1'), objects = new Map<number, string>(), begins = /(?<!\d)(\d{1,10})\s+\d{1,10}\s+obj\b/g
  let left = mostUnpacked, end = 0
  for (let found = begins.exec(text); found !== null; found = begins.exec(text)) {
    const from = found.index + found[0].length
    if (end >= 0 && end < from) end = text.indexOf('endobj', from)
    const to = end < 0 ? text.length : end, body = text.slice(from, Math.min(to, from + 100_000)), data = /\bstream\r?\n/.exec(body), dictionary = data === null ? text.slice(from, to) : body.slice(0, data.index)
    objects.set(Number(found[1]), dictionary)
    if (data === null) { begins.lastIndex = to; continue }
    const starts = from + data.index + data[0].length, length = numberAfter(dictionary, 'Length'), said = length === undefined ? -1 : starts + length, stops = said > 0 && text.slice(said, said + 12).trimStart().startsWith('endstream') ? said : text.indexOf('endstream', starts)
    if (stops < 0) return unknown()
    begins.lastIndex = stops
    if (!/\/Type\s*\/ObjStm\b/.test(dictionary)) continue
    const inside = unpackedObjects(dictionary, bytes.subarray(starts, stops), left)
    if (isRefusal(inside)) return inside
    left = Math.max(1, left - inside.size)
    for (const [id, its] of inside.objects) objects.set(id, its)
  }
  const follow = (dictionary: string | undefined, name: string): string | undefined => { const id = dictionary === undefined ? undefined : objectAfter(dictionary, name); return id === undefined ? undefined : objects.get(id) }
  for (const [, id] of [...text.matchAll(/\/Root\s+(\d+)\s+\d+\s+R/g)].reverse()) {
    const tree = follow(objects.get(Number(id)), 'Pages'), pages = tree === undefined ? undefined : numberAfter(tree, 'Count') ?? Number(follow(tree, 'Count')?.trim())
    if (pages !== undefined && Number.isInteger(pages) && pages > 0) return pages
  }
  return unknown()
}
