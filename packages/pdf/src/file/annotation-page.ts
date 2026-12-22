import { isRefusal } from '@office/core'
import { literal } from './inserted-pages.ts'
import { reference, type ObjectFile, type Value } from './objects.ts'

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
