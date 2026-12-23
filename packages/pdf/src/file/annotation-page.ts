import type { Sheet } from './page-tree.ts'
import { pageId } from '../model/outline.ts'
import { pdfReference } from './page-links.ts'
import { writeObjects } from './save-pdf.ts'
import { isRefusal, type Refusal } from '@office/core'
import { literal } from './inserted-pages.ts'
import { openObjects, unsupported, type ObjectBody, reference, type ObjectFile, type Value } from './objects.ts'

export function annotationBody(ref: string, body: string) {
  return Uint8Array.from(ref.slice(0, -1) + 'obj\n' + body + '\nendobj', (c) => c.charCodeAt(0))
}
export function annotationPage(file: ObjectFile, ref: string, remove: ReadonlySet<string>, add: readonly string[]) {
  const page = file.resolve(ref)
  if (isRefusal(page) || page.stream !== undefined) return undefined
  const annotations = page.fields.get('/Annots')
  if (annotations !== undefined && (typeof annotations !== 'object' || annotations.kind !== 'array')) return undefined
  const keep = (annotations?.items ?? []).filter((item) => !remove.has(reference(item) ?? ''))
  const items = [...keep, ...add]
  if (items.length > 4096) return undefined
  const fields = new Map<string, Value>()
  for (const [key, value] of page.fields) {
    if (key === '/Annots') continue
    if (items.length > 0 && (key === '/AOBox' || key === '/AOImages')) fields.set('/Annots', { kind: 'array', items })
    fields.set(key, value)
  }
  if (items.length > 0 && !fields.has('/Annots')) fields.set('/Annots', { kind: 'array', items })
  const body = literal({ kind: 'dictionary', fields })
  return body === undefined ? undefined : annotationBody(ref, body)
}
export function writeAnnotations<Item extends { readonly annotation?: string; readonly appearance?: string }>(
  bytes: Uint8Array | Refusal,
  pages: readonly Sheet[],
  before: ReadonlyMap<string, Item>,
  after: ReadonlyMap<string, Item>,
  address: (item: Item) => ReturnType<typeof pageId>,
  objects: (item: Item, appearance: string, unit: number) => { readonly annotation: string; readonly form: string },
) {
  if (isRefusal(bytes) || before === after) return bytes
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const bodies: ObjectBody[] = []
  for (let i = 1; i <= file.count; i++) {
    const ref = i + ' 0 R'
    const generation = file.free.get(i)
    if (generation !== undefined) {
      bodies.push({ generation })
      continue
    }
    if (isRefusal(file.resolve(ref))) return unsupported()
    const body = file.raw(ref)
    if (body === undefined) return unsupported()
    bodies.push(body)
  }
  const changed = new Set<ReturnType<typeof pageId>>()
  const remove = new Set<string>()
  const add = new Map<ReturnType<typeof pageId>, string[]>()
  for (const [id, item] of before) {
    if (after.has(id)) continue
    if (item.annotation === undefined || item.appearance === undefined) return unsupported()
    for (const ref of [item.annotation, item.appearance]) {
      remove.add(ref)
      bodies[Number.parseInt(ref, 10) - 1] = { generation: 1 }
    }
    changed.add(address(item))
  }
  const units = new Map(pages.map((page) => [pageId(page.id), page.unit]))
  for (const [id, item] of after) {
    const prior = before.get(id)
    if (prior === item) continue
    const target = address(item),
      unit = units.get(target)
    if (unit === undefined) return unsupported()
    if (prior !== undefined) {
      const { annotation, appearance } = prior
      if (annotation === undefined || appearance === undefined || address(prior) !== target) return unsupported()
      const result = objects(item, appearance, unit)
      bodies[Number.parseInt(annotation, 10) - 1] = annotationBody(annotation, result.annotation)
      bodies[Number.parseInt(appearance, 10) - 1] = annotationBody(appearance, result.form)
      continue
    }
    const ref = String(bodies.length + 1) + ' 0 R',
      appearance = String(bodies.length + 2) + ' 0 R'
    const result = objects(item, appearance, unit)
    bodies.push(annotationBody(ref, result.annotation), annotationBody(appearance, result.form))
    changed.add(target)
    add.set(target, [...(add.get(target) ?? []), ref])
  }
  for (const target of changed) {
    const ref = pdfReference(target)
    const page = annotationPage(file, ref, remove, add.get(target) ?? [])
    if (page === undefined) return unsupported()
    bodies[Number.parseInt(ref, 10) - 1] = page
  }
  return writeObjects(file, bodies)
}
