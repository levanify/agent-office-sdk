import { Result, Schema } from 'effect'
import { readForms } from './acro-form.ts'
import type { FormField } from '../model/form-field.ts'
import { readAs, isRefusal, type Refusal } from '@office/core'
import { LinkId, type PageLink } from '../model/links.ts'
import { Anchor, SavedRegion, type RegionData, type PdfLink } from '../model/link-regions.ts'
import { pageId } from '../model/outline.ts'
import { invalid, reference, unsupported, type ObjectFile, type Value } from './objects.ts'
import { decode } from './pdf-string.ts'
import type { Sheet } from './page-tree.ts'
const readLinkId = Schema.decodeUnknownSync(LinkId)

export interface Annotation extends PageLink {
  readonly ref: string
}
export function pdfReference(id: string) {
  return id.slice(2, -1).replace('g', ' ') + ' R'
}
function fit(value: Value | undefined) {
  if (typeof value !== 'object' || value.kind !== 'array' || value.items.length !== 2 || value.items[1] !== '/Fit')
    return undefined
  return reference(value.items[0])
}
export function pageLinks(
  pages: readonly Sheet[],
  file: ObjectFile,
): (RegionData & { readonly fields: readonly FormField[] }) | Refusal {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const form = readForms(pages, file, catalog.fields.get('/AcroForm'))
  if (isRefusal(form)) return form
  const targets = new Set(pages.map(({ id }) => id))
  const entries = new Map<LinkId, SavedRegion>(),
    names = new Map<Anchor, SavedRegion['page']>()
  const dests = catalog.fields.get('/Dests')
  if (dests !== undefined) {
    if (typeof dests !== 'object' || dests.kind !== 'dictionary' || dests.fields.size > 4096) return unsupported()
    for (const [key, value] of dests.fields) {
      const name = readAs(Anchor, key.slice(1)),
        target = fit(value)
      if (Result.isFailure(name) || target === undefined || !targets.has(target)) return invalid()
      names.set(name.success, pageId(target))
    }
  }
  for (const page of pages) {
    const list = page.annotations
    if (list === undefined) continue
    if (typeof list !== 'object' || list.kind !== 'array' || list.items.length + entries.size > 4096)
      return unsupported()
    for (const entry of list.items) {
      const ref = reference(entry)
      if (ref === undefined) return unsupported()
      const id = readLinkId('l_' + ref.replace(' ', 'g').replace(' ', ''))
      if (entries.has(id)) return invalid()
      const object = file.resolve(ref)
      if (isRefusal(object)) return object
      const { fields } = object
      if (fields.get('/Subtype') === '/Widget') {
        if (form.widgets.has(ref)) continue
        return invalid()
      }
      if (
        object.stream !== undefined ||
        fields.size !== 5 ||
        fields.get('/Type') !== '/Annot' ||
        fields.get('/Subtype') !== '/Link'
      )
        return unsupported()
      const dest = fields.get('/Dest'),
        border = fields.get('/Border'),
        rect = fields.get('/Rect'),
        action = fields.get('/A')
      if (
        typeof border !== 'object' ||
        border.kind !== 'array' ||
        border.items.length !== 3 ||
        border.items.some((n) => n !== 0)
      )
        return unsupported()
      if (typeof rect !== 'object' || rect.kind !== 'array' || rect.items.length !== 4) return invalid()
      const [left, bottom, right, top] = rect.items
      if (
        typeof left !== 'number' ||
        typeof bottom !== 'number' ||
        typeof right !== 'number' ||
        typeof top !== 'number' ||
        left >= right ||
        bottom >= top
      )
        return invalid()
      let destination
      if (action !== undefined) {
        if (
          typeof action !== 'object' ||
          action.kind !== 'dictionary' ||
          action.fields.size !== 2 ||
          action.fields.get('/S') !== '/URI'
        )
          return unsupported()
        const uri = action.fields.get('/URI')
        if (typeof uri !== 'string' || !uri.startsWith('(')) return unsupported()
        destination = { kind: 'web', url: decode(uri) }
      } else if (typeof dest === 'string' && dest.startsWith('/')) {
        const name = readAs(Anchor, dest.slice(1))
        if (Result.isFailure(name) || !names.has(name.success)) return invalid()
        destination = { kind: 'named', name: name.success }
      } else {
        const target = fit(dest)
        if (target === undefined) return unsupported()
        if (!targets.has(target)) return invalid()
        destination = { kind: 'page', target: pageId(target) }
      }
      const result = readAs(SavedRegion, { page: pageId(page.id), region: { left, bottom, right, top }, destination })
      if (Result.isFailure(result)) return unsupported()
      entries.set(id, result.success)
    }
  }
  return { entries, names, fields: form.fields }
}

export function directLinks(links: readonly PdfLink[]): readonly Annotation[] {
  const result: Annotation[] = []
  for (const {
    id,
    page,
    region: { left, right, bottom, top },
    destination,
  } of links) {
    if (destination.kind === 'page')
      result.push({ id, page, rect: [left, bottom, right, top], target: destination.page, ref: pdfReference(id) })
  }
  return result
}
export function visibleLinks(links: readonly Annotation[]): readonly PageLink[] {
  return links.map(({ id, page, rect, target }) => ({ id, page, rect, target }))
}
