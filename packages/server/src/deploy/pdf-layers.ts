import { placeFrom, refuse, type Place, type Refusal } from '@office/core'
import { setLayer, type Layer, type PdfReader } from '@office/pdf'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

export function readLayers(reader: PdfReader, ask: ReadAsk): ReadPart | Refusal {
  if (ask.what !== 'object') return refuse('invalid', 'Read PDF layers with object')
  const layers = reader.layers()
  const start = Number(ask.after ?? 0)
  if (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= layers.length))
    return refuse('invalid', 'Use a PDF layer continuation')
  const end = Math.min(layers.length, start + ask.limit, start + 64)
  const marks = new Map<Place, string>([[placeFrom('pdfLayerConfiguration'), printOfContent(layers)]])
  const objects = layers.slice(start, end).map((layer) => {
    const { id, ...pdfLayer } = layer
    marks.set(placeFrom(id), printOfContent(layer))
    return { id, kind: 'layer', place: 'pdf.layers', pdfLayer }
  })
  return { objects, marks, ...(end < layers.length ? { next: String(end) } : {}) }
}
export function layerSummary(item: Layer) {
  return {
    place: placeFrom(item.id),
    shownAt: placeFrom('pdf.layers'),
    text:
      item.name +
      ' · ' +
      item.order +
      ' · ' +
      (item.view ? 'Visible' : 'Hidden') +
      ' · ' +
      (item.print ? 'Print' : 'Do not print'),
    wrote: true as const,
  }
}
export function layerDifferences(before: PdfReader, after: PdfReader) {
  const old = new Map(before.layers().map((layer) => [layer.id, printOfContent(layer)]))
  return after.layers().flatMap((layer) => {
    if (old.get(layer.id) === printOfContent(layer)) return []
    const { place, text } = layerSummary(layer)
    return [{ place, category: setLayer.name, detail: text }]
  })
}
