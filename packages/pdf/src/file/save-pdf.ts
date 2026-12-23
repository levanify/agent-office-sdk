import { literal } from './inserted-pages.ts'
import { isRefusal, type Refusal } from '@office/core'
import { importedRuns } from './imported-runs.ts'
import { textObjects } from './text-boxes.ts'
import { pictureObjects, type PageData } from './placed-images.ts'
import type { ImageReader } from '../model/placed-image.ts'
import type { Layer } from '../model/layers.ts'
import { layerObjects, type Groups } from './optional-content.ts'
import type { Bookmark } from '../model/outline.ts'
import { invalid, reference, unsupported, type ObjectBody, type ObjectFile, type Value } from './objects.ts'
import { outlineObjects } from './outlines.ts'
import type { Annotation } from './page-links.ts'
import type { Sheet } from './page-tree.ts'

const ascii = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0))

function retained(
  value: Value,
  limit: number,
  free: ReadonlyMap<number, number>,
  reserved: ReadonlySet<string>,
  seen: (id: string) => void,
): boolean {
  if (typeof value === 'object') {
    const items = value.kind === 'array' ? value.items : [...value.fields.values()]
    return items.every((item) => retained(item, limit, free, reserved, seen))
  }
  const id = reference(value)
  if (id === undefined) return true
  seen(id)
  const n = Number.parseInt(id, 10)
  return !reserved.has(id) && n > 0 && n <= limit && !free.has(n) && id === `${n} 0 R`
}

export function baseObjects(file: ObjectFile, removed: ReadonlySet<string>, pages: readonly Sheet[], text: PageData) {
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
  if (
    file.trailer.size !== 2 ||
    file.trailer.get('/Size') !== file.count + 1 ||
    catalog.stream !== undefined ||
    [...catalog.fields.keys()].some(
      (key) => !['/Type', '/Pages', '/Outlines', '/OCProperties', '/Dests', '/AcroForm'].includes(key),
    )
  )
    return unsupported()
  const owners = new Map<string, string>()
  for (const [i, id] of text.targets.entries()) {
    const page = pages[i],
      stream = reference(page?.contents)
    if (page !== undefined && stream !== undefined && (text.stories.has(id) || text.imagePages.has(id)))
      owners.set(page.id, stream)
  }
  const reserved = new Set(owners.values())
  const bodies: ObjectBody[] = [],
    references = new Map<string, number>()
  const seen = (id: string): void => {
    references.set(id, (references.get(id) ?? 0) + 1)
  }
  let remaining = file.bytes.length
  for (let i = 1; i <= limit; i++) {
    const generation = free.get(i)
    if (generation !== undefined) {
      bodies.push({ generation })
      continue
    }
    const ref = `${i} 0 R`,
      object = file.resolve(ref)
    if (isRefusal(object)) return object
    const raw = file.raw(ref)
    if (raw === undefined || raw.length > remaining) return invalid()
    remaining -= raw.length
    for (const [key, value] of object.fields) {
      if (ref === file.root && key === '/Outlines') continue
      if (key === '/Contents' && owners.get(ref) === value) continue
      if (!retained(value, limit, free, reserved, seen)) return unsupported()
    }
    bodies.push(raw)
  }
  for (const picture of text.images.values()) {
    const ref = text.imageRefs.get(picture.asset.data)
    if (ref === undefined) return unsupported()
    const count = references.get(ref)
    if (count === undefined || count === 0) return unsupported()
    references.set(ref, count - 1)
  }
  for (const ref of text.imageRefs.values()) if (references.get(ref) !== 0) return unsupported()
  return { bodies, ...importedRuns(pages, file.resolve, text, references) }
}

export function savePdf(
  file: ObjectFile,
  pages: readonly Sheet[],
  bodies: readonly ObjectBody[],
  entries: readonly Bookmark[],
  changed: readonly Annotation[],
  groups: Groups,
  layers: readonly Layer[],
  text: PageData,
  state: ImageReader,
  ordered: readonly Sheet[] = pages,
): Uint8Array | Refusal {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const pageTree = reference(catalog.fields.get('/Pages'))
  if (pageTree === undefined || !/^%PDF-[12]\.\d[\r\n]/.test(String.fromCharCode(...file.bytes.subarray(0, 9))))
    return unsupported()
  const boxes = textObjects(pages, text, state.stories, bodies.length)
  if (isRefusal(boxes)) return boxes
  const pictures = pictureObjects(pages, text, state, bodies.length + boxes.added.length)
  if (isRefusal(pictures)) return pictures
  const added = [...boxes.added, ...pictures.added]
  const root = bodies.length + added.length + 1,
    outlines = outlineObjects(entries, ordered, root)
  const output = [...bodies]
  const link = entries.length === 0 ? '' : ` /Outlines ${root} 0 R`
  const dests = catalog.fields.get('/Dests')
  const named = dests === undefined ? '' : literal(dests)
  if (named === undefined) return unsupported()
  const form = catalog.fields.get('/AcroForm')
  const keep = form === undefined ? '' : literal(form)
  if (keep === undefined) return unsupported()
  const formPart = keep === '' ? '' : ' /AcroForm ' + keep
  const names = named === '' ? '' : ' /Dests ' + named
  const optional = layerObjects(groups, layers)
  const replacements = new Map(changed.map((item) => [item.ref, item]))
  for (const [i, body] of bodies.entries()) {
    if (!(body instanceof Uint8Array)) continue
    const ref = `${i + 1} 0 R`
    const item = replacements.get(ref),
      group = optional.objects.get(ref),
      replacement = boxes.replacements.get(ref) ?? pictures.replacements.get(ref)
    if (boxes.removed.has(ref) || pictures.removed.has(ref)) output[i] = { generation: 1 }
    else if (replacement !== undefined) output[i] = ascii(`${i + 1} 0 obj\n${replacement}\nendobj`)
    else if (group !== undefined) output[i] = ascii(`${i + 1} 0 obj\n${group}\nendobj`)
    else if (item !== undefined) {
      const dest = ordered[item.target - 1]
      if (dest === undefined) return invalid()
      output[i] = ascii(
        `${i + 1} 0 obj\n<< /Type /Annot /Subtype /Link /Rect [${item.rect.join(' ')}] /Border [0 0 0] /Dest [${dest.id} /Fit] >>\nendobj`,
      )
    } else if (ref === file.root)
      output[i] = ascii(
        `${i + 1} 0 obj\n<< /Type /Catalog /Pages ${pageTree}${link}${optional.catalog}${names}${formPart} >>\nendobj`,
      )
  }
  for (const [i, body] of added.entries()) output.push(ascii(`${bodies.length + i + 1} 0 obj\n${body}\nendobj`))
  for (const [i, body] of outlines.entries()) output.push(ascii(`${root + i} 0 obj\n${body}\nendobj`))
  return writeObjects(file, output)
}
export function writeObjects(
  file: Pick<ObjectFile, 'root' | 'bytes'>,
  bodies: readonly ObjectBody[],
): Uint8Array | Refusal {
  const size = bodies.length + 1
  if (size > 50000) return unsupported()
  const newline = Uint8Array.of(10),
    chunks: Uint8Array[] = [file.bytes.subarray(0, 8), newline]
  const vacant = new Map<number, number>()
  let next = 0
  for (let i = bodies.length; i > 0; i--) {
    if (bodies[i - 1] instanceof Uint8Array) continue
    vacant.set(i, next)
    next = i
  }
  const freeEntry = (to: number, generation: number) =>
    String(to).padStart(10, '0') + ' ' + String(generation).padStart(5, '0') + ' f \n'
  let length = 9,
    offsets = freeEntry(next, 65535)
  const add = (bytes: Uint8Array): void => {
    offsets += String(length).padStart(10, '0') + ' 00000 n \n'
    chunks.push(bytes, newline)
    length += bytes.length + 1
  }
  for (const [i, body] of bodies.entries()) {
    if (!(body instanceof Uint8Array)) {
      offsets += freeEntry(vacant.get(i + 1) ?? 0, body.generation)
      continue
    }
    add(body)
  }
  const end = ascii(
    `xref\n0 ${size}\n${offsets}trailer\n<< /Size ${size} /Root ${file.root} >>\nstartxref\n${length}\n%%EOF\n`,
  )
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
