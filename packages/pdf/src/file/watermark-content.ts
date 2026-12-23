import { isRefusal, refuse } from '@office/core'
import { markBox, type Stamps } from '../model/watermark.ts'
import { readTextPages } from './text-boxes.ts'
import { readPictures } from './placed-images.ts'
import { dictionary, unsupported, type Dictionary, type ObjectFile, type Value } from './objects.ts'
import type { Sheet } from './page-tree.ts'
interface Image {
  readonly id: string
  readonly width: number
  readonly height: number
}
export function markImages(file: ObjectFile, pages: readonly Sheet[], stamps: Stamps) {
  const images = new Map<string, Image>()
  if (!stamps.some((mark) => 'image' in mark.asset)) return images
  const text = readTextPages(file, pages)
  if (isRefusal(text)) return text
  const data = readPictures(file, pages, text)
  if (isRefusal(data)) return data
  for (const { asset } of stamps) {
    if (!('image' in asset)) continue
    const picture = data.images.get(asset.image)
    if (picture === undefined) return refuse('deleted', 'The picture used for this watermark is missing')
    const id = data.imageRefs.get(picture.asset.data)
    if (id === undefined) return unsupported()
    images.set(asset.image, { id, ...picture.asset.pixels })
  }
  return images
}
export function matrix({ unit, left, bottom, right, top, angle }: Sheet, x: number, y: number) {
  const s = 1 / unit
  switch (angle) {
    case 90:
      return [0, s, -s, 0, left + y * s, bottom + x * s]
    case 180:
      return [-s, 0, 0, -s, right - x * s, bottom + y * s]
    case 270:
      return [0, -s, s, 0, right - y * s, top - x * s]
    default:
      return [s, 0, 0, s, left + x * s, top - y * s]
  }
}
const dict = (fields: Dictionary): Value => ({ kind: 'dictionary', fields })
export function withMarks(file: ObjectFile, page: Sheet, base: Dictionary, images: ReadonlyMap<string, Image>) {
  const fields = new Map(base)
  let background = '',
    foreground = ''
  function put(category: string, key: string, value: Value) {
    const existing = fields.get(category)
    const source = existing === undefined ? new Map<string, Value>() : dictionary(existing, file.resolve)
    if (isRefusal(source) || source.has(key)) return false
    fields.set(category, dict(new Map(source).set(key, value)))
    return true
  }
  for (const { layer, asset, opacity } of page.watermarks ?? []) {
    const key = layer === 'background' ? '/AOBg' : '/AOFg'
    const state = dict(
      new Map<string, Value>([
        ['/Type', '/ExtGState'],
        ['/ca', opacity],
        ['/CA', opacity],
      ]),
    )
    if (!put('/ExtGState', key, state)) return unsupported()
    const image = 'image' in asset ? images.get(asset.image) : undefined
    const box =
      'text' in asset
        ? markBox(page, asset.text.length * 0.6, 1)
        : image === undefined
          ? undefined
          : markBox(page, image.width, image.height)
    if (box === undefined || box.width < 1 || box.height < 1 || Math.max(box.width, box.height) > 10000000)
      return unsupported()
    const placement = matrix(page, box.x, box.y + box.height * ('text' in asset ? 0.8 : 1))
    if (placement.some((n) => !Number.isFinite(n) || Math.abs(n) > 10000000)) return unsupported()
    let content = 'q ' + key + ' gs ' + placement.map((n) => n.toFixed(9)).join(' ') + ' cm '
    if ('text' in asset)
      content +=
        'BT /AOH ' + box.height.toFixed(6) + ' Tf 0 0 Td (' + asset.text.replaceAll(/[()\\]/g, '\\$&') + ') Tj ET'
    else {
      if (image === undefined || !put('/XObject', key, image.id)) return unsupported()
      content += box.width.toFixed(6) + ' 0 0 ' + box.height.toFixed(6) + ' 0 0 cm ' + key + ' Do'
    }
    if (layer === 'background') background = content + ' Q\n'
    else foreground = content + ' Q\n'
  }
  return { resources: dict(fields), background, foreground }
}
