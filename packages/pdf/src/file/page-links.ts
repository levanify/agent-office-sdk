import { isRefusal, type Refusal } from '@office/core'
import { LinkId, type PageLink } from '../model/links.ts'
import { invalid, reference, unsupported, type Resolve } from './objects.ts'
import type { Sheet } from './page-tree.ts'

export interface Annotation extends PageLink { readonly ref: string }

export function pageLinks(pages: readonly Sheet[], resolve: Resolve): readonly Annotation[] | Refusal {
  const targets = new Map(pages.map(({ id }, index) => [id, index + 1]))
  const seen = new Set<string>(), links: Annotation[] = []
  for (const [index, page] of pages.entries()) {
    const list = page.annotations
    if (list === undefined) continue
    if (typeof list !== 'object' || list.kind !== 'array' || list.items.length + links.length > 4096) return unsupported()
    for (const entry of list.items) {
      const ref = reference(entry)
      if (ref === undefined) return unsupported()
      if (seen.has(ref)) return invalid()
      seen.add(ref)
      const object = resolve(ref)
      if (isRefusal(object)) return object
      const { fields } = object
      if (object.stream !== undefined || fields.size !== 5 || fields.get('/Type') !== '/Annot' || fields.get('/Subtype') !== '/Link') return unsupported()
      const dest = fields.get('/Dest'), border = fields.get('/Border'), rect = fields.get('/Rect')
      if (typeof dest !== 'object' || dest.kind !== 'array' || dest.items.length !== 2 || dest.items[1] !== '/Fit') return unsupported()
      if (typeof border !== 'object' || border.kind !== 'array' || border.items.length !== 3 || border.items.some((n) => n !== 0)) return unsupported()
      if (typeof rect !== 'object' || rect.kind !== 'array' || rect.items.length !== 4) return invalid()
      const [left, bottom, right, top] = rect.items
      if (typeof left !== 'number' || typeof bottom !== 'number' || typeof right !== 'number' || typeof top !== 'number' || left >= right || bottom >= top) return invalid()
      if (![left, bottom, right, top].every((n) => Number.isInteger(n) && Math.abs(n) <= 1000000)) return unsupported()
      const target = targets.get(reference(dest.items[0]) ?? '')
      if (target === undefined) return invalid()
      const id = LinkId.parse('l_' + ref.replace(' ', 'g').replace(' ', ''))
      links.push({ ref, id, page: index + 1, target, rect: Object.freeze([left, bottom, right, top]) })
    }
  }
  return links
}

export function visibleLinks(links: readonly Annotation[]): readonly PageLink[] {
  return links.map(({ id, page, rect, target }) => ({ id, page, rect, target }))
}
