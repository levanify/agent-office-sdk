import { isRefusal, placeFrom, refuse, type Refusal, type Recorded } from '@office/core'
import {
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
  'Use object with place pdf.images 1 for managed placement IDs, boxes, pixel sizes and angles on page 1. Follow next. Editors upload a baseline RGB JPEG up to 512 KiB, then use insertImage with page, unique id such as i_A, upload ID as asset and box. Use setImageBounds with id and box to move or resize. Supply x, y, width and height in points from the visible top left before page rotation.'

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
  const objects = items.slice(start, end).map(({ id, box, pixels, angle }) => ({
    id,
    place,
    kind: 'image',
    pdf: {
      page,
      width: view.frame.width,
      height: view.frame.height,
      matrix: view.matrix,
      warnings: [],
      placement: { box: { ...box }, pixels: { ...pixels }, angle: angle ?? 0 },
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
export function imageSummary(reader: PdfReader, written: ReadonlySet<string>, recorded: Recorded) {
  const changed = recorded.edits.some((item) => item.edit === insertImage.name || item.edit === setImageBounds.name)
  return reader
    .images()
    .filter((item) => written.has(item.id))
    .map((item) => ({
      place: placeFrom(item.id),
      shownAt: placeFrom('page ' + item.page),
      wrote: true as const,
      text: changed ? size(item) : item.id + ' rotated to ' + (item.angle ?? 0) + '°',
    }))
}
export function imageDifferences(before: PdfReader, after: PdfReader) {
  const previous = new Map(before.images().map((item) => [item.id, item]))
  const differences = []
  for (const item of after.images()) {
    const prior = previous.get(item.id)
    previous.delete(item.id)
    const place = placeFrom('page ' + item.page)
    if (prior === undefined) differences.push({ place, category: insertImage.name, detail: 'Inserted ' + size(item) })
    else {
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
  for (const item of previous.values())
    differences.push({
      place: placeFrom('page ' + item.page),
      category: insertImage.name,
      detail: 'Removed ' + item.id,
    })
  return differences
}
