import { isRefusal, placeFrom, refuse, type Place, type Refusal } from '@office/core'
import { setLinkTarget, setPdfLink, type PdfReader, type PdfSource, type PdfLink, type Viewport } from '@office/pdf'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

function region(
  { matrix: [a, b, c, d, e, f], frame }: Viewport,
  { region: { left: x, bottom: y, right, top } }: PdfLink,
) {
  const x1 = a * x + c * y + e,
    x2 = a * right + c * top + e,
    y1 = b * x + d * y + f,
    y2 = b * right + d * top + f
  const left = Math.max(0, Math.min(x1, x2)),
    upper = Math.max(0, Math.min(y1, y2))
  const width = Math.min(frame.width, Math.max(x1, x2)) - left,
    height = Math.min(frame.height, Math.max(y1, y2)) - upper
  return width > 0 && height > 0 ? ([left, upper, width, height] as const) : undefined
}
export function readLinks(reader: PdfReader, ask: ReadAsk, place: string): ReadPart | Refusal {
  const source = /^pdf\.links ([1-9][0-9]{0,4})$/.exec(place)
  if (ask.what !== 'object' || source === null)
    return refuse('invalid', 'Read internal links with object and pdf.links followed by a page number')
  const page = Number(source[1])
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const links = reader.pdfLinks().flatMap((item) => {
    if (item.page !== page) return []
    const bounds = region(view, item)
    return bounds === undefined ? [] : [{ item, bounds }]
  })
  const start = Number(ask.after ?? 0)
  if (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= links.length))
    return refuse('invalid', 'Use a PDF link continuation')
  const end = Math.min(links.length, start + ask.limit, start + 64)
  const marks = new Map<Place, string>()
  const objects = links.slice(start, end).map(({ item, bounds }) => {
    marks.set(placeFrom(item.id), printOfContent(item))
    const destination = item.destination
    const data =
      destination.kind === 'web'
        ? { url: destination.url }
        : destination.kind === 'named'
          ? { name: destination.name, target: destination.page }
          : { target: destination.page }
    return {
      id: item.id,
      place: placeFrom('page ' + page),
      kind: 'link',
      pdf: {
        page,
        width: view.frame.width,
        height: view.frame.height,
        matrix: view.matrix,
        warnings: [],
        link: { ...data, region: { ...item.region }, bounds },
      },
    }
  })
  return { objects, marks, ...(end < links.length ? { next: String(end) } : {}) }
}
export function readNames(reader: PdfReader, ask: ReadAsk): ReadPart | Refusal {
  if (ask.what !== 'object') return refuse('invalid', 'Read named destinations with object')
  const names = reader.namedDestinations()
  const start = Number(ask.after ?? 0)
  if (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= names.length))
    return refuse('invalid', 'Use a named destination continuation')
  const end = Math.min(names.length, start + ask.limit, start + 64)
  const objects = []
  for (const { name, page } of names.slice(start, end)) {
    const view = reader.navigate({ page, zoom: 1 })
    if (isRefusal(view)) return view
    objects.push({
      id: view.id,
      place: placeFrom('page ' + page),
      kind: 'destination',
      text: name,
      pdf: { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [] },
    })
  }
  return {
    objects,
    marks: new Map([[placeFrom('pdfNames'), printOfContent(names)]]),
    ...(end < names.length ? { next: String(end) } : {}),
  }
}
export function linkSummary(item: PdfLink) {
  const dest = item.destination
  return {
    place: placeFrom(item.id),
    shownAt: placeFrom('page ' + item.page),
    text: dest.kind === 'web' ? item.id + ' links to a web address' : item.id + ' links to page ' + dest.page,
    wrote: true as const,
  }
}
export function changedLinks(before: PdfSource, after: PdfSource) {
  const prior = before.regions?.entries
  const names = new Map(before.reader.namedDestinations().map((entry) => [entry.name, entry.page]))
  return after.reader
    .pdfLinks()
    .filter(
      (item) =>
        JSON.stringify(prior?.get(item.id)) !== JSON.stringify(after.regions?.entries.get(item.id)) ||
        (item.destination.kind === 'named' && names.get(item.destination.name) !== item.destination.page),
    )
    .map((item) => {
      const change = linkSummary(item)
      const old = prior?.get(item.id)
      return {
        category:
          old?.destination.kind === 'page' && item.destination.kind === 'page' ? setLinkTarget.name : setPdfLink.name,
        place: change.shownAt,
        detail: change.text,
      }
    })
}
