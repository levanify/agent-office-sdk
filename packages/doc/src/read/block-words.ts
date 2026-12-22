import { indexLabels } from '../model/index-marks.ts'
import { chartSays, openChart } from '@office/draw'
import { child, elementsOf, everyElement, type Element } from '@office/ooxml'
import { picturesIn, type Picture } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn, rowsOf } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import type { LiveField } from '../model/page-fields.ts'
import { columnCount, seatsOf } from '../model/table-grid.ts'
import { idOf } from '../model/tree.ts'

export const wordsIn = (text: string): string => text.replaceAll('\uFFFC', '').trim()
export const shorter = (text: string, most = 120): string => {
  const line = text.replaceAll('\uFFFC', '').replace(/\s+/g, ' ').trim()
  return line.length > most ? `${line.slice(0, most)}...` : line
}
export function textOfParagraph(doc: DocReader, p: Element, live?: LiveField): string {
  const { text, pieces } = doc.inline(p)
  if (live === undefined || !doc.holds(p).fields) return text.replaceAll('\v', '\n')
  const block = idOf(p),
    whole = new Map<Element, string>(),
    labels = indexLabels(p, (seat) => live(seat, '?', block))
  for (const x of pieces)
    if (x.field !== undefined && x.deleted === undefined)
      whole.set(x.field.start, (whole.get(x.field.start) ?? '') + x.text)
  const shown = pieces.map((x, i) => {
    const now =
      x.deleted !== undefined || x.field === undefined
        ? undefined
        : (labels?.get(x.field.start) ?? live(x.field, whole.get(x.field.start) ?? '', block))
    return x.deleted !== undefined
      ? ''
      : now === undefined
        ? x.text
        : x.field?.start === pieces[i - 1]?.field?.start
          ? ''
          : now
  })
  return shown.join('').replaceAll('\v', '\n')
}
export const textInside = (doc: DocReader, holder: Element, live?: LiveField): string =>
  [...paragraphsIn(elementsOf(holder))].map((p) => textOfParagraph(doc, p, live)).join('\n')
export function tableRows(doc: DocReader, table: Element, live?: LiveField): readonly (readonly string[])[] {
  const wide = columnCount(table)
  return rowsOf(table).map((row, i) => {
    const line = Array.from({ length: wide }, () => '')
    for (const s of seatsOf(row, i)) if (s.merge !== 'goes-on') line[s.column] = textInside(doc, s.cell, live)
    return line
  })
}
const oneLine = (text: string): string => text.replace(/\n+/g, ' ')
export function textOfBlock(doc: DocReader, e: Element, live?: LiveField): string {
  if (e.name === 'w:p') return textOfParagraph(doc, e, live)
  return e.name === 'w:tbl'
    ? tableRows(doc, e, live)
        .map((row) => row.map(oneLine).join(' | '))
        .join('\n')
    : textInside(doc, e, live)
}
export function kindOfParagraph(doc: DocReader, id: BlockId, p: Element): string {
  const { outline } = doc.formatting.paragraph(p),
    label = doc.label(id)
  if (outline !== undefined) return `heading ${outline + 1}${label === undefined ? '' : `, numbered ${label.text}`}`
  return label === undefined ? 'paragraph' : label.level.format === 'bullet' ? 'bullet' : `list item ${label.text}`
}
export const kindOfBlock = (doc: DocReader, id: BlockId, e: Element): string =>
  e.name === 'w:p'
    ? kindOfParagraph(doc, id, e)
    : e.name === 'w:tbl'
      ? 'table'
      : e.name === 'w:tc'
        ? 'table cell'
        : e.name === 'w:tr'
          ? 'table row'
          : e.name === 'w:footnote'
            ? 'footnote'
            : e.name === 'w:endnote'
              ? 'endnote'
              : 'part'

export function chartWords(doc: DocReader, { block, drawing }: Picture, original = false): string {
  const id = [...everyElement(drawing)].find((e) => e.name === 'c:chart')?.attributes['r:id'],
    target = doc.relation(doc.storyOf(block)?.path ?? doc.main, id)?.target,
    xml = target === undefined ? undefined : doc.chart(target),
    opened = xml?.name !== 'c:chartSpace' ? undefined : openChart({ xml })
  if (opened === undefined || opened.kind === 'kept')
    return `A chart that we show and keep, but cannot read. ${opened?.why ?? 'Its data is not in this file'}`
  const { kind, title, columns, rows, more, notes } = chartSays(opened.chart, { original })
  return [
    title === '' ? `A ${kind} chart` : `A ${kind} chart: ${title}`,
    columns.join(' | '),
    ...rows.map((r) => r.join(' | ')),
    ...(more > 0 ? [`and ${more} more rows`] : []),
    ...notes,
  ].join('\n')
}
export function pictureWords(doc: DocReader, picture: Picture, original = false): string {
  if (picture.chart) return chartWords(doc, picture, original)
  const about = [...everyElement(picture.drawing)].find((e) => e.name === 'wp:docPr')?.attributes,
    said = about?.['descr'] ?? about?.['title'] ?? ''
  return said === '' ? 'A picture without a description' : said
}
export const hasPicture = (doc: DocReader, e: Element): boolean =>
  [...paragraphsIn([e])].some((p) => {
    const id = idOf(p)
    return id !== undefined && picturesIn(doc, p, id).length > 0
  })
export const styleSaid = (name: string): string => `${name.slice(0, 1).toUpperCase()}${name.slice(1)}`
export const styleOfParagraph = (doc: DocReader, p: Element): string =>
  styleSaid(
    doc.formatting.sheet.style(doc.formatting.styleOf(p))?.name ??
      child(child(p, 'w:pPr'), 'w:pStyle')?.attributes['w:val'] ??
      'Normal',
  )
