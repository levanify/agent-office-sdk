import { Schema } from 'effect'
import { isRefusal, placeFrom, refuse, type Refusal, type Recorded } from '@office/core'
import {
  imageCrop,
  imageOrder,
  insertImage,
  setImageBounds,
  imageRotation,
  type PdfSource,
  type PdfReader,
  type PlacedImage,
} from '@office/pdf'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

export const imageHints =
  'Use object with place pdf.images 1 for managed placement IDs, boxes, pixel sizes and angles on page 1. Follow next. Editors upload a baseline RGB JPEG up to 512 KiB, then use insertImage with page, unique id such as i_A, upload ID as asset and box. Use setImageBounds with id and box to move or resize. Supply x, y, width and height in points from the visible top left before page rotation. For imageCrop set object to one placement ID and clip to x, y, width and height in whole source pixels from the top left, or null to clear. The full image remains recoverable. For imageOrder send objects as unique IDs from one page and position as front or back. Inspection lists pictures from back to front.'

export function readImages({ reader }: PdfSource, ask: ReadAsk, place: string): ReadPart | Refusal {
  const page = Number(place.slice('pdf.images '.length))
  if (ask.what !== 'object' || !/^pdf\.images [1-9][0-9]*$/.test(place) || page > reader.count)
    return refuse('invalid', 'Use object with pdf.images and a page number')
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const items = reader.images().filter((item) => item.page === page)
  const start = Number(ask.after ?? 0)
  if (
    !Number.isSafeInteger(start) ||
    start < 0 ||
    (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= items.length))
  )
    return refuse('invalid', 'Use the next PDF placement cursor')
  const end = Math.min(start + ask.limit, items.length)
  const objects = items.slice(start, end).map(({ id, box, pixels, angle, clip }) => ({
    id,
    place,
    kind: 'image',
    pdf: {
      page,
      width: view.frame.width,
      height: view.frame.height,
      matrix: view.matrix,
      warnings: [],
      placement: {
        ...(clip === undefined ? {} : { clip: { ...clip } }),
        box: { ...box },
        pixels: { ...pixels },
        angle: angle ?? 0,
      },
    },
  }))
  return {
    objects,
    marks: new Map([[placeFrom('page ' + page), printOfContent([view.id, view.frame, view.matrix, items])]]),
    ...(end < items.length ? { next: String(end) } : {}),
  }
}
function size({ id, box, angle }: PlacedImage) {
  return id + ' at ' + box.x + ', ' + box.y + ' · ' + box.width + ' × ' + box.height + ' pt · ' + (angle ?? 0) + '°'
}
function cropDescription({ id, clip }: PlacedImage) {
  return clip === undefined
    ? 'Cleared crop for ' + id
    : id + ' cropped to ' + clip.width + ' × ' + clip.height + ' pixels at ' + clip.x + ', ' + clip.y
}
const changedCrop = Schema.Struct({ object: Schema.String })
const changedOrder = Schema.Struct({ after: Schema.Array(Schema.String).check(Schema.isMaxLength(128)) })
const changedBounds = Schema.Struct({ id: Schema.String })
const changedImage = Schema.Struct({ image: changedBounds })
export function imageSummary(reader: PdfReader, written: ReadonlySet<string>, recorded: Recorded) {
  const images = reader.images()
  const crops = new Set<string>(),
    ordered = new Set<string>(),
    changed = new Set<string>(),
    turned = new Set<string>()
  for (const entry of recorded.edits) {
    if (entry.edit === insertImage.name) changed.add(Schema.decodeUnknownSync(changedImage)(entry.recorded).image.id)
    if (entry.edit === setImageBounds.name) changed.add(Schema.decodeUnknownSync(changedBounds)(entry.recorded).id)
    if (entry.edit === imageRotation.name) turned.add(Schema.decodeUnknownSync(changedBounds)(entry.recorded).id)
    if (entry.edit === imageCrop.name) crops.add(Schema.decodeUnknownSync(changedCrop)(entry.recorded).object)
    if (entry.edit === imageOrder.name)
      for (const id of Schema.decodeUnknownSync(changedOrder)(entry.recorded).after) ordered.add(id)
  }
  return images
    .filter((item) => written.has(item.id))
    .map((item) => {
      const descriptions = []
      if (ordered.has(item.id))
        descriptions.push(
          'Paint order ' + (images.filter((image) => image.page === item.page).indexOf(item) + 1) + ' · ' + item.id,
        )
      if (crops.has(item.id)) descriptions.push(cropDescription(item))
      if (changed.has(item.id)) descriptions.push(size(item))
      if (turned.has(item.id)) descriptions.push(item.id + ' rotated to ' + (item.angle ?? 0) + '°')
      return {
        place: placeFrom(item.id),
        shownAt: placeFrom('page ' + item.page),
        wrote: true as const,
        text: descriptions.join(' · '),
      }
    })
}
export function imageDifferences(before: PdfReader, after: PdfReader) {
  const original = before.images(),
    current = after.images()
  const previous = new Map(original.map((item) => [item.id, item]))
  const differences = []
  for (const item of current) {
    const prior = previous.get(item.id)
    previous.delete(item.id)
    const place = placeFrom('page ' + item.page)
    if (prior === undefined) differences.push({ place, category: insertImage.name, detail: 'Inserted ' + size(item) })
    else {
      if (JSON.stringify(prior.clip) !== JSON.stringify(item.clip))
        differences.push({ place, category: imageCrop.name, detail: cropDescription(item) })
      if (JSON.stringify(prior.box) !== JSON.stringify(item.box))
        differences.push({ place, category: setImageBounds.name, detail: size(item) })
      if ((prior.angle ?? 0) !== (item.angle ?? 0))
        differences.push({
          place,
          category: imageRotation.name,
          detail: item.id + ' rotated to ' + (item.angle ?? 0) + '°',
        })
    }
  }
  for (const page of new Set(current.map((item) => item.page))) {
    const ids = current.filter((item) => item.page === page).map((item) => item.id)
    const prior = original.filter((item) => ids.includes(item.id)).map((item) => item.id)
    if (ids.filter((id) => prior.includes(id)).some((id, i) => id !== prior[i]))
      differences.push({
        place: placeFrom('page ' + page),
        category: imageOrder.name,
        detail: 'Changed picture paint order',
      })
  }
  for (const item of previous.values())
    differences.push({
      place: placeFrom('page ' + item.page),
      category: insertImage.name,
      detail: 'Removed ' + item.id,
    })
  return differences
}
