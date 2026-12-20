import { isRefusal, type Refusal } from '@office/core'
import { importedRuns } from './imported-runs.ts'
import { textObjects, type TextPages } from './text-boxes.ts'
import { pictureObjects, type PageData } from './placed-images.ts'
import type { ImageReader } from '../model/placed-image.ts'
import type { Layer } from '../model/layers.ts'
import { layerObjects, type Groups } from './optional-content.ts'
import type { Bookmark } from '../model/outline.ts'
import { invalid, reference, unsupported, type ObjectFile, type Value } from './objects.ts'
import { outlineObjects } from './outlines.ts'
import type { Annotation } from './page-links.ts'
import type { Sheet } from './page-tree.ts'

const ascii = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0))

function retained(value: Value, limit: number, reserved: ReadonlySet<string>, seen: (id: string) => void): boolean {
  if (typeof value === 'object') {
    const items = value.kind === 'array' ? value.items : [...value.fields.values()]
    return items.every((item) => retained(item, limit, reserved, seen))
  }
  const id = reference(value)
  if (id === undefined) return true
  seen(id)
  const n = Number.parseInt(id, 10)
  return !reserved.has(id) && n > 0 && n <= limit && id === `${n} 0 R`
}

export function baseObjects(file: ObjectFile, removed: ReadonlySet<string>, pages: readonly Sheet[], text: TextPages) {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const limit = file.count - removed.size
  if (file.trailer.size !== 2 || file.trailer.get('/Size') !== file.count + 1 || catalog.stream !== undefined || [...catalog.fields.keys()].some((key) => !['/Type', '/Pages', '/Outlines', '/OCProperties'].includes(key))) return unsupported()
  for (let i = limit + 1; i <= file.count; i++) if (!removed.has(`${i} 0 R`)) return unsupported()
  const owners = new Map<string, string>()
  for (const [i, id] of text.targets.entries()) {
    const page = pages[i], stream = reference(page?.contents)
    if (page !== undefined && stream !== undefined && (text.stories.has(id) || text.imagePages.has(id))) owners.set(page.id, stream)
  }
  const reserved = new Set(owners.values())
  const bodies: Uint8Array[] = [], references = new Map<string, number>()
  const seen = (id: string): void => { references.set(id, (references.get(id) ?? 0) + 1) }
  let remaining = file.bytes.length
  for (let i = 1; i <= limit; i++) {
    const ref = `${i} 0 R`, object = file.resolve(ref)
    if (isRefusal(object)) return object
    const raw = file.raw(ref)
    if (raw === undefined || raw.length > remaining) return invalid()
    remaining -= raw.length
    for (const [key, value] of object.fields) {
      if (ref === file.root && key === '/Outlines') continue
      if (key === '/Contents' && owners.get(ref) === value) continue
      if (!retained(value, limit, reserved, seen)) return unsupported()
    }
    bodies.push(raw)
  }
  return { bodies, ...importedRuns(pages, file.resolve, text, references) }
}

export function savePdf(file: ObjectFile, pages: readonly Sheet[], bodies: readonly Uint8Array[], entries: readonly Bookmark[], changed: readonly Annotation[], groups: Groups, layers: readonly Layer[], text: PageData, state: ImageReader): Uint8Array | Refusal {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const pageTree = reference(catalog.fields.get('/Pages'))
  if (pageTree === undefined || !/^%PDF-[12]\.\d[\r\n]/.test(String.fromCharCode(...file.bytes.subarray(0, 9)))) return unsupported()
  const boxes = textObjects(pages, text, state.stories, bodies.length)
  if (isRefusal(boxes)) return boxes
  const pictures = pictureObjects(pages, text, state, bodies.length + boxes.added.length)
  const added = [...boxes.added, ...pictures.added]
  const root = bodies.length + added.length + 1, outlines = outlineObjects(entries, pages, root)
  const size = root + outlines.length
  if (size > 50000) return unsupported()
  const newline = Uint8Array.of(10), chunks: Uint8Array[] = [file.bytes.subarray(0, 8), newline]
  let length = 9, offsets = '0000000000 65535 f \n'
  const add = (bytes: Uint8Array): void => {
    offsets += String(length).padStart(10, '0') + ' 00000 n \n'
    chunks.push(bytes, newline)
    length += bytes.length + 1
  }
  const link = entries.length === 0 ? '' : ` /Outlines ${root} 0 R`
  const optional = layerObjects(groups, layers)
  const replacements = new Map(changed.map((item) => [item.ref, item]))
  for (const [i, body] of bodies.entries()) {
    const ref = `${i + 1} 0 R`
    const item = replacements.get(ref), group = optional.objects.get(ref), replacement = boxes.replacements.get(ref) ?? pictures.replacements.get(ref)
    if (replacement !== undefined) add(ascii(`${i + 1} 0 obj\n${replacement}\nendobj`))
    else if (group !== undefined) add(ascii(`${i + 1} 0 obj\n${group}\nendobj`))
    else if (item !== undefined) {
      const dest = pages[item.target - 1]
      if (dest === undefined) return invalid()
      add(ascii(`${i + 1} 0 obj\n<< /Type /Annot /Subtype /Link /Rect [${item.rect.join(' ')}] /Border [0 0 0] /Dest [${dest.id} /Fit] >>\nendobj`))
    } else if (ref === file.root) add(ascii(`${i + 1} 0 obj\n<< /Type /Catalog /Pages ${pageTree}${link}${optional.catalog} >>\nendobj`))
    else add(body)
  }
  for (const [i, body] of added.entries()) add(ascii(`${bodies.length + i + 1} 0 obj\n${body}\nendobj`))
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
