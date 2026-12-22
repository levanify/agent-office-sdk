import { isRefusal, placeFrom, refuse, type Refusal, type Recorded } from '@office/core'
import type { IndexedPdfReader } from '@office/pdf'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

export function readPageIndex(reader: IndexedPdfReader, ask: ReadAsk): ReadPart | Refusal {
  if (ask.what !== 'object') return refuse('invalid', 'Use an object read to inspect PDF pages')
  const rows = reader.pageIndex({ media: true })
  if (isRefusal(rows)) return rows
  const start = Number(ask.after ?? 0)
  if (!Number.isSafeInteger(start) || start < 0 || start >= rows.length)
    return refuse('invalid', 'Use the PDF page continuation')
  const end = Math.min(rows.length, start + ask.limit, start + 64)
  const images = reader.images()
  const objects = []
  for (const { id, page, ...arrangement } of rows.slice(start, end)) {
    const view = reader.navigate({ page, zoom: 1 })
    if (isRefusal(view)) return view
    const pictures = images.filter((item) => item.page === page).map((item) => item.id)
    objects.push({
      id,
      place: placeFrom('page ' + page),
      kind: 'page',
      text: 'Page ' + page,
      pdf: {
        page,
        arrangement: pictures.length === 0 ? arrangement : { ...arrangement, pictures },
        width: view.frame.width,
        height: view.frame.height,
        matrix: view.matrix,
        warnings: [],
      },
    })
  }
  return {
    objects,
    marks: new Map([[placeFrom('pdfPages'), printOfContent(rows)]]),
    ...(end < rows.length ? { next: String(end) } : {}),
  }
}
export function arrangementDifferences(before: IndexedPdfReader, after: IndexedPdfReader) {
  const prior = before.pageIndex({ media: true }),
    current = after.pageIndex({ media: true })
  if (isRefusal(prior) || isRefusal(current)) return []
  const from = new Map(prior.map((row) => [row.id, row]))
  const ids = new Set(current.map((row) => row.id))
  const changed = []
  for (const item of prior)
    if (!ids.has(item.id))
      changed.push({ place: placeFrom('page ' + item.page), category: 'deletePages', detail: 'Removed ' + item.id })
  for (const item of current) {
    const was = from.get(item.id)
    if (was === undefined) continue
    const place = placeFrom('page ' + item.page)
    if (before.count === after.count && was.page !== item.page)
      changed.push({
        place,
        category: 'movePages',
        detail: item.id + ' moved from page ' + was.page + ' to ' + item.page,
      })
    if (
      was.unit !== item.unit ||
      was.crop.some((v, i) => v !== item.crop[i]) ||
      was.media?.some((v, i) => v !== item.media?.[i])
    )
      changed.push({ place, category: 'pageBoxes', detail: item.id + ' changed media, crop or unit' })
    if (was.bates !== item.bates)
      changed.push({
        place,
        category: 'bates',
        detail: item.id + (item.bates === undefined ? ' removed Bates label' : ' assigned ' + item.bates),
      })
    if (JSON.stringify(was.watermarks) !== JSON.stringify(item.watermarks))
      changed.push({ place, category: 'watermark', detail: item.id + ' changed watermark layers' })
    if (JSON.stringify(was.running) !== JSON.stringify(item.running))
      changed.push({ place, category: 'pageFurniture', detail: item.id + ' changed running text' })
    if (was.angle !== item.angle)
      changed.push({ place, category: 'rotatePages', detail: item.id + ' rotated to ' + item.angle + '°' })
  }
  return changed
}
export function arrangementSummary(recorded: Recorded, count: number) {
  return recorded.edits.flatMap(({ edit }) => {
    const verb =
      edit === 'bates'
        ? 'Changed Bates labels on'
        : edit === 'watermark'
          ? 'Updated marks on'
          : edit === 'pageFurniture'
            ? 'Updated running text on'
            : edit === 'pageBoxes'
              ? 'Resized'
              : edit === 'movePages'
                ? 'Reordered'
                : edit === 'rotatePages'
                  ? 'Rotated'
                  : edit === 'deletePages'
                    ? 'Removed'
                    : edit === 'restorePages'
                      ? 'Restored'
                      : undefined
    return verb === undefined
      ? []
      : [
          {
            place: placeFrom('pdfPages'),
            shownAt: placeFrom('pdf.pages'),
            text: verb + ' PDF pages · ' + count + ' total',
            wrote: true as const,
          },
        ]
  })
}
