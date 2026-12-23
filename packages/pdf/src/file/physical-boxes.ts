import { isRefusal, refuse, type Refusal } from '@office/core'
import { boxes, coordinates } from '../model/box-geometry.ts'
import type { Box } from '../model/page-space.ts'
import type { Boxed } from '../model/page-arrangement.ts'
import { invalid, unsupported, type ObjectFile, type Value } from './objects.ts'
import type { Sheet } from './page-tree.ts'
const clipping = () =>
  refuse('unsupported', 'Use integer coordinates and scale one and keep all editable text and images inside the crop')
function shifted(source: Value, offset: number, page: Sheet, crop: Box): Value | Refusal {
  if (typeof source !== 'object' || source.kind !== 'array') return invalid()
  const items = [...source.items]
  const [x, y, width, height] = items.slice(offset)
  if (typeof x !== 'number' || typeof y !== 'number' || typeof width !== 'number' || typeof height !== 'number')
    return invalid()
  const left = x + page.left - crop.left,
    top = y + crop.top - page.top
  if (left < 0 || top < 0 || left + width > crop.right - crop.left || top + height > crop.top - crop.bottom)
    return clipping()
  items[offset] = left
  items[offset + 1] = top
  return { kind: 'array', items }
}
function placements(input: ReadonlyMap<string, Value>, page: Sheet, crop: Box, step: Boxed) {
  const fields = new Map(input)
  const text = fields.get('/AOBox'),
    pictures = fields.get('/AOImages')
  if (text === undefined && pictures === undefined) return fields
  if (step.scale !== 1 || ![...step.media, ...step.crop].every(Number.isInteger)) return clipping()
  if (text !== undefined) {
    const adjusted = shifted(text, 0, page, crop)
    if (isRefusal(adjusted)) return adjusted
    fields.set('/AOBox', adjusted)
  }
  if (pictures !== undefined) {
    if (typeof pictures !== 'object' || pictures.kind !== 'array') return invalid()
    const items = []
    for (const item of pictures.items) {
      const adjusted = shifted(item, 1, page, crop)
      if (isRefusal(adjusted)) return adjusted
      items.push(adjusted)
    }
    fields.set('/AOImages', { kind: 'array', items })
  }
  return fields
}
export function physicalBoxes(file: ObjectFile, page: Sheet, step: Boxed) {
  const pair = boxes(step.media, step.crop, step.scale)
  if (!pair) return refuse('invalid', 'Use positive media and crop rectangles, with the crop wholly inside the media')
  const leaf = file.resolve(page.id)
  if (isRefusal(leaf)) return leaf
  if (leaf.stream !== undefined) return unsupported()
  const same = (a: readonly number[], b: readonly number[]) => a.every((item, i) => item === b[i])
  if (page.unit === step.scale && same(coordinates(page.media), step.media) && same(coordinates(page), step.crop))
    return undefined
  const fields = placements(leaf.fields, page, pair.crop, step)
  if (isRefusal(fields)) return fields
  fields.set('/MediaBox', { kind: 'array', items: step.media })
  fields.set('/CropBox', { kind: 'array', items: step.crop })
  if (step.scale !== page.unit) fields.set('/UserUnit', step.scale)
  return fields
}
