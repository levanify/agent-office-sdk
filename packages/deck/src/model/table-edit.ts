import { Schema } from 'effect'
import { taking, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { LinkedNumber } from '@office/draw'
import { child, element, numberAt, without, withAttributes, withChild, type Element } from '@office/ooxml'
import { anchorOf, columnLetters, type Anchor } from './address.ts'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { toPoints, toUnits } from './ids.ts'
import { order } from './order.data.ts'
import { positionIn, withPosition, plain, transformOf, readTransform } from './position.ts'
import { pieceChange } from './shape-changes.ts'
import {
  FillInput,
  LineInput,
  ParagraphStyleInput,
  TextStyleInput,
  withFill,
  withParagraphStyle,
  withTextStyle,
} from './style-input.ts'
import { gridOf, mapCells, rowsOf, type CellRange, isCovered } from './table-cells.ts'
import { tableIn } from './table-ids.ts'
import { movedAnchors } from './table-anchors.ts'
import { ownersOf } from './table-shape.ts'
import { lostLinks, shapeAtAddress, type FoundShape } from './targets.ts'
import { bodyText, changeParagraphs, changeRuns, emptyBody, plainText, replaceWhole } from './text-body.ts'
import { columnIds, rowIds } from './table-ids.ts'
import { saidWords, Words } from './words.ts'
import { replaced } from './pieces.ts'

export interface TablePlace extends FoundShape {
  readonly table: Element
}
export function tableAt(deck: DeckReader, address: string): TablePlace | Refusal<'invalid'> {
  const place = shapeAtAddress(deck, address)
  if (!('shape' in place)) return place
  const table = place.shape.element.name === 'p:graphicFrame' ? tableIn(place.shape.element) : undefined
  return table === undefined
    ? refuse('invalid', `${address} is a ${place.shape.kind} and not a table`)
    : { ...place, table }
}
const CellContent = Schema.Union([
  Schema.String.check(Schema.isMaxLength(100_000)),
  taking({ linked: LinkedNumber }),
  taking({ text: Words }),
  Schema.Null,
])
export type CellContent = typeof CellContent.Type
export const Texts = Schema.Array(Schema.Array(CellContent).check(Schema.isMaxLength(200)))
  .check(Schema.isMaxLength(1_000))
  .annotate({
    description:
      'Cell rows. null keeps a cell. {"linked":{"artifact":"a_1","address":"Model!C12"}} tracks a sheet number. Mix with text via {"text":[{"text":"EUR "},{"linked":...}]}',
  })
const inset = Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1000)))
export const CellStyleInput = taking({
  fill: Schema.optional(FillInput),
  text: Schema.optional(TextStyleInput),
  paragraph: Schema.optional(ParagraphStyleInput),
  anchor: Schema.optional(Schema.Literals(['top', 'middle', 'bottom'])),
  borders: Schema.optional(
    taking({
      left: Schema.optional(LineInput),
      right: Schema.optional(LineInput),
      top: Schema.optional(LineInput),
      bottom: Schema.optional(LineInput),
      all: Schema.optional(LineInput),
    }),
  ),
  margins: Schema.optional(taking({ left: inset, right: inset, top: inset, bottom: inset })),
})
export type CellStyleInput = typeof CellStyleInput.Type

const withCellBody = (cell: Element, change: (body: Element) => Element): Element =>
  replaced(cell, ['a:txBody'], [change(child(cell, 'a:txBody') ?? emptyBody('a:txBody'))], order.cell)
export const withCellText = (cell: Element, text: string): Element =>
  withCellBody(cell, (body) => replaceWhole(body, plainText(text)))
const anchors = { top: 't', middle: 'ctr', bottom: 'b' } as const
export function withCellStyle(cell: Element, style: Omit<CellStyleInput, 'borders'>): Element {
  const body = child(cell, 'a:txBody') ?? emptyBody('a:txBody'),
    all = { from: 0, to: bodyText(body).length },
    { text, paragraph } = style
  const worded = text === undefined ? body : changeRuns(body, all, (s) => withTextStyle(s, text)),
    laid = paragraph === undefined ? worded : changeParagraphs(worded, all, (s) => withParagraphStyle(s, paragraph))
  let settings = child(cell, 'a:tcPr') ?? element('a:tcPr')
  if (style.anchor !== undefined) settings = withAttributes(settings, { anchor: anchors[style.anchor] })
  if (style.margins !== undefined)
    for (const [name, value] of [
      ['marL', style.margins.left],
      ['marR', style.margins.right],
      ['marT', style.margins.top],
      ['marB', style.margins.bottom],
    ] as const)
      if (value !== undefined) settings = withAttributes(settings, { [name]: toUnits(value) })
  if (style.fill !== undefined) settings = withFill(settings, style.fill, order.cellSettings)
  return withChild(withChild(without(cell, 'a:tcPr'), laid, order.cell), settings, order.cell)
}

const ownerNamed = (table: Element, row: number, column: number): string => {
  const owner = ownersOf(table)[row]?.[column]
  return owner === undefined ? 'its first cell' : `${columnLetters(owner.column + 1)}${owner.row + 1}`
}
interface Written {
  readonly table: Element
  readonly lost: readonly DeckChange[]
  readonly linked: readonly DeckChange[]
}
export function writtenCells(
  deck: DeckReader,
  place: Pick<Anchor, 'slide'> & Required<Pick<Anchor, 'shape'>> & { readonly table: Element },
  range: CellRange,
  content: readonly (readonly CellContent[])[],
  context: Context,
): Written | Refusal<'invalid'> {
  const height = range.bottom - range.top + 1,
    width = range.right - range.left + 1,
    rows = rowIds(place.table),
    columns = columnIds(place.table),
    lost: DeckChange[] = [],
    linked: DeckChange[] = [],
    wrong: Refusal<'invalid'>[] = []
  if (content.length > height || content.some((row) => row.length > width))
    return refuse('invalid', `The content is larger than the ${height} rows and ${width} columns of those cells`)
  const table = mapCells(place.table, (cell, y, x) => {
    const said = content[y - range.top]?.[x - range.left],
      row = rows[y],
      column = columns[x]
    if (
      y < range.top ||
      x < range.left ||
      said === undefined ||
      said === null ||
      row === undefined ||
      column === undefined
    )
      return cell
    if (isCovered(cell)) {
      if (said !== '')
        wrong.push(
          refuse(
            'invalid',
            `${columnLetters(x + 1)}${y + 1} is covered by a merged cell. Write to ${ownerNamed(place.table, y, x)}`,
          ),
        )
      return cell
    }
    const at = { slide: place.slide, shape: place.shape, cell: { row, column } },
      instead = (next: Element): Element => {
        lost.push(...lostLinks(deck, at, child(cell, 'a:txBody'), child(next, 'a:txBody')))
        return next
      }
    if (typeof said === 'string') return instead(withCellText(cell, said))
    const words = saidWords('linked' in said ? [said] : said.text, anchorOf(at), context)
    if (isRefusal(words)) {
      wrong.push(words)
      return cell
    }
    linked.push(...words.linked)
    return instead(withCellBody(cell, (body) => words.finished(replaceWhole(body, words.text), 0)))
  })
  return wrong[0] ?? { table, lost, linked }
}

export function tableChanges(deck: DeckReader, place: TablePlace, next: Element): readonly DeckChange[] {
  const transform = transformOf(place.shape.element),
    now =
      transform === undefined
        ? (positionIn({ shapes: [place.shape.element], type: undefined }) ?? plain({ x: 0, y: 0, width: 0, height: 0 }))
        : readTransform(transform)
  const sum = (list: readonly Element[], name: string): number =>
    list.reduce((total, e) => total + toPoints(numberAt(e, name) ?? 0), 0)
  const before = { width: sum(gridOf(place.table), 'w'), height: sum(rowsOf(place.table), 'h') },
    after = { width: sum(gridOf(next), 'w'), height: sum(rowsOf(next), 'h') }
  const table = [
    pieceChange(place.slide.id, place.shape.id, 'table', next),
    ...movedAnchors(deck, place, place.table, next),
  ]
  if (Math.abs(before.width - after.width) < 0.01 && Math.abs(before.height - after.height) < 0.01) return table
  return [
    ...table,
    pieceChange(
      place.slide.id,
      place.shape.id,
      'position',
      withPosition(transform, 'p:xfrm', { ...now, width: after.width, height: after.height }),
    ),
  ]
}
export const widthOf = (table: Element): number =>
  gridOf(table).reduce((total, e) => total + toPoints(numberAt(e, 'w') ?? 0), 0)
