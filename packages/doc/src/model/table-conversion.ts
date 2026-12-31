import { oneBy, taking, isRefusal, refuse, type Context } from '@office/core'
import { child, elementsOf, everyElement, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { readSpot } from './address.ts'
import { separated } from './block-steps.ts'
import { paragraphsFor, tableFor } from './content-blocks.ts'
import type { DocReader } from './doc.ts'
import { rowsOf } from './flow.ts'
import { Making } from './making.ts'
import { roomAt } from './measures.ts'
import { idsIn } from './story.ts'
import { columnCount, isHiddenRow, seatsOf } from './table-grid.ts'
import { At, found, putting, seatBefore, type Invalid } from './targets.ts'
import { idOf } from './tree.ts'

const delimiters = { tab: '\t', comma: ',', semicolon: ';', pipe: '|' } as const
const delimiter = Schema.Literals(['tab', 'comma', 'semicolon', 'pipe']).annotate({
  description:
    'Quote a field containing this separator, a double quote or a line break. Double quotes inside quoted fields.',
})
export const Conversion = oneBy('direction', [
  taking({ direction: Schema.Literal('toTable'), from: At, through: Schema.optional(At), delimiter }).annotate({
    description: 'Replace whole consecutive text paragraphs with a rectangular table',
  }),
  taking({ direction: Schema.Literal('toText'), table: At, delimiter }).annotate({
    description: 'Replace a rectangular table with plain delimited text',
  }),
])
export type Conversion = typeof Conversion.Type
const tooLarge = () =>
  refuse('invalid', 'Convert at most 200,000 characters in 5,000 lines, 63 columns and 60,000 cells')
function records(input: string, separator: string): string[][] | Invalid {
  if (input.length > 200_000) return tooLarge()
  const rows: string[][] = []
  let row: string[] = [],
    start = 0,
    quoted = false,
    closed = false
  for (let i = 0; i <= input.length; i++) {
    const ch = input[i]
    if (quoted) {
      if (ch === undefined) return refuse('invalid', 'Close the quoted field before the end of the selection')
      if (ch === '"') {
        if (input[i + 1] === '"') i++
        else {
          quoted = false
          closed = true
        }
      }
    } else if (ch === undefined || ch === separator || ch === '\n') {
      row.push(closed ? input.slice(start + 1, i - 1).replaceAll('""', '"') : input.slice(start, i))
      if (row.length > 63) return tooLarge()
      start = i + 1
      closed = false
      if (ch !== separator) {
        if (rows[0] !== undefined && rows[0].length !== row.length)
          return refuse(
            'invalid',
            'Every row must have the same number of fields. Include a separator for each trailing blank',
          )
        rows.push(row)
        row = []
      }
    } else if (closed) return refuse('invalid', 'Only a separator or a new row can follow a closing quote')
    else if (ch === '"') {
      if (i !== start) return refuse('invalid', 'Quote the entire field and double any quotes inside it')
      quoted = true
    }
  }
  return rows
}

function plain(doc: DocReader, p: Element): boolean {
  const id = idOf(p)
  return (
    p.name === 'w:p' &&
    id !== undefined &&
    doc.label(id) === undefined &&
    elementsOf(p).every(
      (item) =>
        item.name === 'w:pPr' ||
        (item.name === 'w:r' &&
          elementsOf(item).every((r) => r.name === 'w:t' || r.name === 'w:tab' || r.name === 'w:rPr')),
    )
  )
}
const sensitive = () =>
  refuse('invalid', 'Choose plain text without fields, links, tracked changes, comments or protected content')
function textFor(doc: DocReader, table: Element, separator: string): string | Invalid {
  const width = columnCount(table),
    rows = rowsOf(table)
  if (rows.length > 5_000 || width > 63 || width * rows.length > 60_000) return tooLarge()
  if (
    width === 0 ||
    rows.length === 0 ||
    elementsOf(table).some((c) => !['w:tblPr', 'w:tblGrid', 'w:tr'].includes(c.name))
  )
    return sensitive()
  const lines: string[] = []
  let length = 0,
    paragraphs = 0
  for (const [index, row] of rows.entries()) {
    const seats = seatsOf(row, index)
    if (
      isHiddenRow(row) ||
      elementsOf(row).some((c) => c.name !== 'w:trPr' && c.name !== 'w:tc') ||
      seats.length !== width ||
      seats.some(
        (s, i) =>
          s.wide !== 1 ||
          s.column !== i ||
          s.merge !== 'none' ||
          child(child(s.cell, 'w:tcPr'), 'w:hMerge') !== undefined,
      )
    )
      return refuse('invalid', 'Use an unmerged, visible rectangular table')
    const cells: string[] = []
    for (const { cell } of seats) {
      const parts = elementsOf(cell).filter((c) => c.name !== 'w:tcPr')
      if (parts.length === 0 || !parts.every((p) => plain(doc, p))) return sensitive()
      const value = parts.map((p) => doc.inline(p).text).join('\n')
      const field = value.includes(separator) || /["\n]/.test(value) ? '"' + value.replaceAll('"', '""') + '"' : value
      length += field.length + (lines.length === 0 && cells.length === 0 ? 0 : 1)
      paragraphs += parts.length - 1
      if (length > 200_000 || paragraphs + rows.length > 5_000) return tooLarge()
      cells.push(field)
    }
    lines.push(cells.join(separator))
  }
  return lines.join('\n')
}

export function convertTable(doc: DocReader, input: Conversion, context: Context) {
  const first = found(doc, input.direction === 'toText' ? input.table : input.from)
  if (isRefusal(first)) return first
  const last = input.direction === 'toTable' && input.through !== undefined ? found(doc, input.through) : first
  if (isRefusal(last)) return last
  const body = doc.body.blocks,
    start = body.findIndex((e) => idOf(e) === first.id),
    end = body.findIndex((e) => idOf(e) === last.id)
  if (
    start < 0 ||
    end < start ||
    [first, last].some(
      ({ spot }) => spot.words !== undefined || spot.drawing !== undefined || spot.inside !== undefined,
    )
  )
    return refuse('invalid', 'Select whole blocks of the main document in reading order')
  const blocks = body.slice(start, end + 1),
    ids = blocks.flatMap((b) => idOf(b) ?? [])
  if (ids.length !== blocks.length || blocks.length > 5_000) return tooLarge()
  const inside = new Set<string>(blocks.flatMap(idsIn))
  if (
    [...doc.margin.comments, ...doc.margin.links, ...doc.margin.sources].some((item) =>
      inside.has(readSpot(item.at)?.block ?? ''),
    )
  )
    return sensitive()
  for (const block of blocks)
    for (const item of everyElement(block)) {
      if (
        item.name.endsWith('Change') ||
        /^w:(sectPr|ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|vanish|webHidden|sdt|numPr)$/.test(item.name)
      )
        return sensitive()
    }
  const seat = seatBefore(doc, first.id)
  if (isRefusal(seat)) return seat
  const making = new Making(doc, context),
    separator = delimiters[input.delimiter]
  const replace = (made: readonly Element[]) =>
    making.steps([putting(seat, separated(doc, seat, made, making.block, new Set(ids))), { kind: 'take', ids }])
  if (input.direction === 'toText') {
    if (first.element.name !== 'w:tbl') return refuse('invalid', 'Name the entire table to convert')
    const paragraph = textFor(doc, first.element, separator)
    if (typeof paragraph !== 'string') return paragraph
    const made = paragraphsFor(making, { paragraph })
    return isRefusal(made) ? made : replace(made)
  }
  if (!blocks.every((b) => plain(doc, b))) return sensitive()
  const content = records(blocks.map((b) => doc.inline(b).text).join('\n'), separator)
  if (isRefusal(content)) return content
  const table = tableFor(making, { content, headingRows: 0, totalRow: false }, roomAt(doc, first.id).width)
  return isRefusal(table) ? table : replace([table])
}
