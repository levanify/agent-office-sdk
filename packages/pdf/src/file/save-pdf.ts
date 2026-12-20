import { isRefusal, type Refusal } from '@office/core'
import type { Bookmark } from '../model/outline.ts'
import { invalid, reference, unsupported, type ObjectFile, type Value } from './objects.ts'
import { outlineObjects } from './outlines.ts'
import type { Annotation } from './page-links.ts'
import type { Sheet } from './page-tree.ts'

const ascii = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0))

type Body = Uint8Array | { readonly generation: number }

function retained(value: Value, limit: number, free: ReadonlyMap<number, number>): boolean {
  if (typeof value === 'object') {
    const items = value.kind === 'array' ? value.items : [...value.fields.values()]
    return items.every((item) => retained(item, limit, free))
  }
  const id = reference(value)
  if (id === undefined) return true
  const n = Number.parseInt(id, 10)
  return n > 0 && n <= limit && !free.has(n) && id === `${n} 0 R`
}

export function baseObjects(file: ObjectFile, removed: ReadonlySet<string>): readonly Body[] | Refusal {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const free = new Map(file.free)
  for (const ref of removed) {
    const id = Number.parseInt(ref, 10)
    if (id < 1 || id > file.count || ref !== `${id} 0 R`) return unsupported()
    free.set(id, 1)
  }
  let limit = file.count
  while (removed.has(`${limit} 0 R`)) limit--
  if (file.trailer.size !== 2 || file.trailer.get('/Size') !== file.count + 1 || catalog.stream !== undefined || catalog.fields.size !== (removed.size === 0 ? 2 : 3)) return unsupported()
  const bodies: Body[] = []
  let remaining = file.bytes.length
  for (let i = 1; i <= limit; i++) {
    const generation = free.get(i)
    if (generation !== undefined) {
      bodies.push({ generation })
      continue
    }
    const ref = `${i} 0 R`, object = file.resolve(ref)
    if (isRefusal(object)) return object
    const raw = file.raw(ref)
    if (raw === undefined || raw.length > remaining) return invalid()
    remaining -= raw.length
    for (const [key, value] of object.fields) {
      if (ref === file.root && key === '/Outlines') continue
      if (!retained(value, limit, free)) return unsupported()
    }
    bodies.push(raw)
  }
  return bodies
}

export function savePdf(file: ObjectFile, pages: readonly Sheet[], bodies: readonly Body[], entries: readonly Bookmark[], changed: readonly Annotation[]): Uint8Array | Refusal {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const pageTree = reference(catalog.fields.get('/Pages'))
  if (pageTree === undefined || !/^%PDF-[12]\.\d[\r\n]/.test(String.fromCharCode(...file.bytes.subarray(0, 9)))) return unsupported()
  const root = bodies.length + 1, outlines = outlineObjects(entries, pages, root)
  const size = root + outlines.length
  if (size > 50000) return unsupported()
  const newline = Uint8Array.of(10), chunks: Uint8Array[] = [file.bytes.subarray(0, 8), newline]
  const vacant = new Map<number, number>()
  let next = 0
  for (let i = bodies.length; i > 0; i--) {
    if (bodies[i - 1] instanceof Uint8Array) continue
    vacant.set(i, next)
    next = i
  }
  const freeEntry = (to: number, generation: number) => String(to).padStart(10, '0') + ' ' + String(generation).padStart(5, '0') + ' f \n'
  let length = 9, offsets = freeEntry(next, 65535)
  const add = (bytes: Uint8Array): void => {
    offsets += String(length).padStart(10, '0') + ' 00000 n \n'
    chunks.push(bytes, newline)
    length += bytes.length + 1
  }
  const link = entries.length === 0 ? '' : ` /Outlines ${root} 0 R`
  const replacements = new Map(changed.map((item) => [item.ref, item]))
  for (const [i, body] of bodies.entries()) {
    if (!(body instanceof Uint8Array)) {
      offsets += freeEntry(vacant.get(i + 1) ?? 0, body.generation)
      continue
    }
    const ref = `${i + 1} 0 R`
    const item = replacements.get(ref)
    if (item !== undefined) {
      const dest = pages[item.target - 1]
      if (dest === undefined) return invalid()
      add(ascii(`${i + 1} 0 obj\n<< /Type /Annot /Subtype /Link /Rect [${item.rect.join(' ')}] /Border [0 0 0] /Dest [${dest.id} /Fit] >>\nendobj`))
    } else if (ref === file.root) add(ascii(`${i + 1} 0 obj\n<< /Type /Catalog /Pages ${pageTree}${link} >>\nendobj`))
    else add(body)
  }
  for (const [i, body] of outlines.entries()) add(ascii(`${root + i} 0 obj\n${body}\nendobj`))
  const end = ascii(`xref\n0 ${size}\n${offsets}trailer\n<< /Size ${size} /Root ${file.root} >>\nstartxref\n${length}\n%%EOF\n`)
  if (length + end.length > 16 * 1024 * 1024) return unsupported()
  const result = new Uint8Array(length + end.length)
  let at = 0
  for (const chunk of chunks) {
    result.set(chunk, at)
    at += chunk.length
  }
  result.set(end, at)
  return result
}
