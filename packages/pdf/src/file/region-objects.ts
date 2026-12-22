import { isRefusal } from '@office/core'
import { type RegionData, type SavedRegion } from '../model/link-regions.ts'
import { type LinkId } from '../model/links.ts'
import { openObjects, unsupported, type ObjectBody, type Value } from './objects.ts'
import { literal } from './inserted-pages.ts'
import { writeObjects } from './save-pdf.ts'
import { pdfReference } from './page-links.ts'

function body(ref: string, contents: string) {
  return Uint8Array.from(ref.slice(0, -1) + 'obj\n' + contents + '\nendobj', (c) => c.charCodeAt(0))
}
function annotation(id: LinkId, { region: { left, bottom, right, top }, destination }: SavedRegion) {
  const action =
    destination.kind === 'page'
      ? '/Dest [' + pdfReference(destination.target) + ' /Fit]'
      : destination.kind === 'named'
        ? '/Dest /' + destination.name
        : '/A << /S /URI /URI (' + destination.url.replaceAll(/[()]/g, '\\$&') + ') >>'
  return body(
    pdfReference(id),
    '<< /Type /Annot /Subtype /Link /Rect [' +
      [left, bottom, right, top].join(' ') +
      '] /Border [0 0 0] ' +
      action +
      ' >>',
  )
}
export function reserve(bodies: readonly ObjectBody[], data: RegionData) {
  const items = [...bodies]
  for (const id of data.entries.keys()) {
    const number = Number.parseInt(pdfReference(id), 10)
    if (number >= 50000) return unsupported()
    while (items.length < number) items.push({ generation: 1 })
  }
  return items
}
export function writeRegions(bytes: Uint8Array, before: RegionData, after: RegionData) {
  if (before === after) return bytes
  const file = openObjects(bytes)
  if (isRefusal(file)) return file
  const bodies: ObjectBody[] = []
  for (let n = 1; n <= file.count; n++) {
    const ref = n + ' 0 R'
    if (!file.free.has(n) && isRefusal(file.resolve(ref))) return unsupported()
    const original = file.raw(ref),
      generation = file.free.get(n)
    if (original !== undefined) bodies.push(original)
    else if (generation !== undefined) bodies.push({ generation })
    else return unsupported()
  }
  const pages = new Set<SavedRegion['page']>()
  for (const [id, item] of before.entries)
    if (!after.entries.has(id)) {
      const index = Number.parseInt(pdfReference(id), 10) - 1
      if (index === bodies.length - 1) bodies.pop()
      else bodies[index] = { generation: 1 }
      pages.add(item.page)
    }
  for (const [id, item] of after.entries) {
    const old = before.entries.get(id)
    if (old === item) continue
    const index = Number.parseInt(pdfReference(id), 10) - 1
    if (index > bodies.length || index < 0 || (old === undefined && bodies[index] instanceof Uint8Array))
      return unsupported()
    bodies[index] = annotation(id, item)
    if (old?.page !== item.page) {
      pages.add(item.page)
      if (old !== undefined) pages.add(old.page)
    }
  }
  const replace = (ref: string, key: string, value: Value | undefined) => {
    const original = file.resolve(ref)
    if (isRefusal(original) || original.stream !== undefined) return false
    const fields = new Map(original.fields)
    if (value === undefined) fields.delete(key)
    else fields.set(key, value)
    const text = literal({ kind: 'dictionary', fields })
    if (text === undefined) return false
    bodies[Number.parseInt(ref, 10) - 1] = body(ref, text)
    return true
  }
  for (const page of pages) {
    const items = Array.from(after.entries).flatMap(([id, item]) => (item.page === page ? [pdfReference(id)] : []))
    if (!replace(pdfReference(page), '/Annots', items.length === 0 ? undefined : { kind: 'array', items }))
      return unsupported()
  }
  if (after.names.size !== 0 || before.names.size !== 0) {
    const fields = new Map<string, Value>()
    for (const [name, target] of after.names)
      fields.set('/' + name, { kind: 'array', items: [pdfReference(target), '/Fit'] })
    if (!replace(file.root, '/Dests', fields.size === 0 ? undefined : { kind: 'dictionary', fields }))
      return unsupported()
  }
  return writeObjects(file, bodies)
}
