import { diagramParts } from '../model/diagram-parts.ts'
import { numberedOn } from '../model/slide-numbers.ts'
import { chartSays, hasRoundedInput, openChart } from '@office/draw'
import { child, childrenOf, writeXml } from '@office/ooxml'
import { anchorOf, shapeAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { placeholderType } from '../model/inherit.ts'
import { withoutOwn } from '../model/names.ts'
import { placeholderOf, textBodyOf, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { tableIn } from '../model/table-ids.ts'
import { bodyText } from '../model/text-body.ts'

const boxes: ReadonlyMap<string, string> = new Map([
  ['title', 'title'],
  ['ctrTitle', 'title'],
  ['subTitle', 'subtitle'],
  ['dt', 'date'],
  ['ftr', 'footer'],
  ['sldNum', 'slide number'],
])
export function kindInWords(shape: ShapeView): string {
  const holder = placeholderOf(shape.shown),
    type = holder === undefined ? undefined : placeholderType(holder)
  const kind = shape.kind === 'kept' ? 'object that is kept as it is' : shape.kind,
    name = type === undefined ? kind : (boxes.get(type) ?? (shape.kind === 'shape' ? 'text' : kind))
  return holder !== undefined && shape.shown.name === 'p:sp' && bodyText(textBodyOf(shape.shown)) === ''
    ? `empty ${name} box`
    : name
}
export const tableRows = (shape: ShapeView): readonly (readonly string[])[] =>
  childrenOf(tableIn(shape.shown), 'a:tr').map((row) =>
    childrenOf(row, 'a:tc').map((cell) =>
      cell.attributes['hMerge'] === '1' || cell.attributes['vMerge'] === '1' ? '' : bodyText(child(cell, 'a:txBody')),
    ),
  )
const oneLine = (text: string): string => text.replace(/[\n\v]+/g, ' ')

export function chartWords(deck: DeckReader, slide: SlideEntry, shape: ShapeView, original = false): string {
  const files = deck.charts.files(anchorOf({ slide, shape })),
    opened = files === undefined ? undefined : openChart(files)
  if (opened === undefined || opened.kind === 'kept')
    return `A chart that we show and keep, but cannot read. ${opened?.why ?? 'Its data is not in this file'}`
  const { kind, title, columns, rows, more, notes } = chartSays(opened.chart, { original })
  return [
    title === '' ? `A ${kind} chart` : `A ${kind} chart: ${title}`,
    ...(!original && hasRoundedInput(opened.chart)
      ? [
          `Some figures are rounded, scaled or hidden. For the exact ones, read Chart data of ${shapeAddress(deck, slide, shape)}`,
        ]
      : []),
    columns.join(' | '),
    ...rows.map((r) => r.join(' | ')),
    ...(more > 0 ? [`and ${more} more rows`] : []),
    ...notes,
  ].join('\n')
}
export function lookOfShape(deck: DeckReader, slide: SlideEntry, shape: ShapeView): string {
  const files = shape.kind === 'chart' ? deck.charts.files(anchorOf({ slide, shape })) : undefined
  const diagram = shape.kind === 'kept' ? diagramParts(deck, slide, shape.shown) : undefined
  return [
    numberedOn(deck, slide, shape.element),
    files?.xml,
    files?.overlay,
    diagram ? deck.tree(diagram.data) : undefined,
  ]
    .flatMap((e) => (e === undefined ? [] : [writeXml(withoutOwn(e), false)]))
    .join('\n')
}
export function wordsOf(deck: DeckReader, slide: SlideEntry, shape: ShapeView, original = false): string {
  if (shape.kind === 'table')
    return tableRows(shape)
      .map((row) => row.map(oneLine).join(' | '))
      .join('\n')
  if (shape.kind === 'chart') return chartWords(deck, slide, shape, original)
  if (!original && shape.kind === 'kept') {
    const diagram = diagramParts(deck, slide, shape.shown)
    if (diagram) return diagram.tree.nodes.map((row) => row.text).join('\n')
  }
  const body = textBodyOf(shape.shown)
  const shown = body === undefined || original ? body : numberedOn(deck, slide, body)
  const text = bodyText(shown).replaceAll('\v', '\n')
  return text === '' && shape.kind !== 'text' ? shape.description : text
}
