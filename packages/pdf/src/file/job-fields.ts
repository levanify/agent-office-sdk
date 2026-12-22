import { isRefusal } from '@office/core'
import { decode } from './pdf-string.ts'
import { dictionary, invalid, reference, unsupported, type ObjectFile, type Value } from './objects.ts'
import type { Sheet } from './page-tree.ts'

export function jobFields(file: ObjectFile, pages: readonly Sheet[], input: Value | undefined) {
  const result = new Map<string, string>()
  if (input === undefined) return result
  const form = dictionary(input, file.resolve)
  if (isRefusal(form)) return form
  const fields = form.get('/Fields')
  if (form.size !== 1 || typeof fields !== 'object' || fields.kind !== 'array' || fields.items.length > 512)
    return unsupported()
  const names = new Set<string>(),
    parents = new Map<string, string>()
  for (const page of pages) {
    const annotations = page.annotations
    if (typeof annotations === 'object' && annotations.kind === 'array') {
      for (const item of annotations.items) {
        const id = reference(item)
        if (id === undefined || parents.has(id)) return invalid()
        parents.set(id, page.id)
      }
    }
  }
  for (const item of fields.items) {
    const ref = reference(item)
    if (ref === undefined) return unsupported()
    const obj = file.resolve(ref)
    if (isRefusal(obj)) return obj
    const data = obj.fields
    const name = decode(data.get('/T')),
      rect = data.get('/Rect')
    if (
      obj.stream !== undefined ||
      data.size !== 9 ||
      data.get('/Type') !== '/Annot' ||
      data.get('/Subtype') !== '/Widget' ||
      data.get('/FT') !== '/Tx' ||
      data.get('/F') !== 2 ||
      data.get('/Ff') !== 1 ||
      name === undefined ||
      !/^[a-zA-Z][a-zA-Z0-9_-]{0,63}$/.test(name) ||
      decode(data.get('/V')) === undefined ||
      typeof rect !== 'object' ||
      rect.kind !== 'array' ||
      rect.items.length !== 4 ||
      rect.items.some((n) => typeof n !== 'number')
    )
      return unsupported()
    if (!parents.has(ref) || data.get('/P') !== parents.get(ref) || names.has(name)) return invalid()
    names.add(name)
    result.set(ref, name)
  }
  return result
}
