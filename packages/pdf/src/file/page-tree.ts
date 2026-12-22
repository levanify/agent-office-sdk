import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Box, PageSpace } from '../model/page-space.ts'
import type { Groups } from './optional-content.ts'
import { invalid, reference, unsupported, type Resolve, type Value } from './objects.ts'

import type { VisibleStamp } from '../model/watermark.ts'
import type { Running } from '../model/page-furniture.ts'
export interface Sheet extends PageSpace {
  readonly bates?: string
  readonly watermarks?: readonly VisibleStamp[]
  readonly running?: Running
  readonly media: Box
  readonly groups: Groups
  readonly annotations: Value | undefined
  readonly id: string
  readonly contents: Value | undefined
  readonly resources: Value | undefined
}
interface Defaults {
  readonly media?: Box
  readonly crop?: Box
  readonly rotation: number
  readonly resources: Value | undefined
}
function box(value: Value): Box | Refusal {
  if (typeof value !== 'object' || value.kind !== 'array' || value.items.length !== 4) return invalid()
  const [left, bottom, right, top] = value.items
  if (
    typeof left !== 'number' ||
    typeof right !== 'number' ||
    typeof top !== 'number' ||
    typeof bottom !== 'number' ||
    right <= left ||
    top <= bottom ||
    Math.max(Math.abs(left), Math.abs(right), Math.abs(top), Math.abs(bottom)) > 1000000
  )
    return invalid()
  return { left, bottom, right, top }
}
const limit = 10000
export function pageTree(
  root: string,
  resolve: Resolve,
  groups: Groups,
): { readonly pages: readonly Sheet[]; readonly available: number } | Refusal {
  const catalog = resolve(root)
  if (isRefusal(catalog)) return catalog
  if (catalog.fields.get('/Type') !== '/Catalog') return invalid()
  const pages: Sheet[] = [],
    seen = new Set<string>()
  function visit(value: Value | undefined, inherited: Defaults, depth: number): Refusal | undefined {
    const id = reference(value)
    if (id === undefined || seen.has(id) || depth > 64 || seen.size >= limit)
      return refuse('invalid', 'Invalid or excessive PDF page tree')
    seen.add(id)
    const node = resolve(id)
    if (isRefusal(node)) return node
    const { fields } = node,
      size = fields.get('/MediaBox'),
      cropBox = fields.get('/CropBox')
    const media = size === undefined ? inherited.media : box(size),
      crop = cropBox === undefined ? inherited.crop : box(cropBox)
    if (isRefusal(media)) return media
    if (isRefusal(crop)) return crop
    const rotation = fields.get('/Rotate') ?? inherited.rotation,
      resources = fields.get('/Resources') ?? inherited.resources
    if (typeof rotation !== 'number' || !Number.isSafeInteger(rotation) || rotation % 90 !== 0) return invalid()
    if (fields.get('/Type') === '/Pages') {
      const kids = fields.get('/Kids'),
        before = pages.length
      if (typeof kids !== 'object' || kids.kind !== 'array') return invalid()
      const defaults = {
        rotation,
        resources,
        ...(media === undefined ? {} : { media }),
        ...(crop === undefined ? {} : { crop }),
      }
      for (const kid of kids.items) {
        const failure = visit(kid, defaults, depth + 1)
        if (failure !== undefined) return failure
      }
      return fields.get('/Count') === pages.length - before ? undefined : invalid()
    }
    if (fields.get('/Type') !== '/Page' || media === undefined) return invalid()
    const unit = fields.get('/UserUnit') ?? 1
    if (typeof unit !== 'number' || unit <= 0) return invalid()
    if (unit > 75000 || fields.has('/Group')) return unsupported()
    const clip = crop ?? media
    const left = Math.max(media.left, clip.left),
      bottom = Math.max(media.bottom, clip.bottom),
      right = Math.min(media.right, clip.right),
      top = Math.min(media.top, clip.top)
    if (right <= left || top <= bottom) return invalid()
    pages.push({
      media,
      groups,
      unit,
      annotations: fields.get('/Annots'),
      id,
      left,
      bottom,
      right,
      top,
      angle: ((rotation % 360) + 360) % 360,
      contents: fields.get('/Contents'),
      resources,
    })
    return undefined
  }
  return (
    visit(catalog.fields.get('/Pages'), { rotation: 0, resources: undefined }, 0) ??
    (pages.length === 0 ? invalid() : { pages, available: limit - seen.size })
  )
}
