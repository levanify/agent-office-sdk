import { z } from 'zod'
import { isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { LinkedNumber } from '@office/draw'
import { child, element, numberAt, without, withAttributes, withChild, type Element } from '@office/ooxml'
import { anchorOf, columnLetters, type Anchor } from './address.ts'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { toPoints, toUnits } from './ids.ts'
import { numberShown } from './linked-number.ts'
import { order } from './order.data.ts'
import { positionIn, withPosition, plain, transformOf, readTransform } from './position.ts'
import { pieceChange } from './shape-changes.ts'
import { FillInput, LineInput, ParagraphStyleInput, TextStyleInput, withFill, withLine, withParagraphStyle, withTextStyle } from './style-input.ts'
import { gridOf, mapCells, rowsOf, type CellRange, isCovered } from './table-cells.ts'
import { tableIn } from './table-ids.ts'
import { movedAnchors } from './table-anchors.ts'
import { ownersOf } from './table-shape.ts'
import { lostLinks, shapeAtAddress, type FoundShape } from './targets.ts'
import { bodyText, changeParagraphs, changeRuns, emptyBody, plainText, putInside, replaceWhole } from './text-body.ts'
import { columnIds, rowIds } from './table-ids.ts'
import { replaced } from './pieces.ts'

export interface TablePlace extends FoundShape { readonly table: Element }
export function tableAt(deck: DeckReader, address: string): TablePlace | Refusal<'invalid'> {
  const place = shapeAtAddress(deck, address)
  if (!('shape' in place)) return place
  const table = place.shape.element.name === 'p:graphicFrame' ? tableIn(place.shape.element) : undefined
  return table === undefined ? refuse('invalid', `${address} is a ${place.shape.kind} and not a table`) : { ...place, table }
}
const CellContent = z.union([z.string().max(100_000), z.strictObject({ linked: LinkedNumber }), z.null()])
export type CellContent = z.infer<typeof CellContent>
export const Texts = z.array(z.array(CellContent).max(200)).max(1_000).describe('Rows of cells. null leaves a cell as it is. { "linked": { "artifact": "a_1", "address": "Model!C12" } } shows a number of a spreadsheet and follows it')
const inset = z.number().min(0).max(1000).optional()
export const CellStyleInput = z.strictObject({
  fill: FillInput.optional(), text: TextStyleInput.optional(), paragraph: ParagraphStyleInput.optional(), anchor: z.enum(['top', 'middle', 'bottom']).optional(),
  borders: z.strictObject({ left: LineInput.optional(), right: LineInput.optional(), top: LineInput.optional(), bottom: LineInput.optional(), all: LineInput.optional() }).optional(),
  margins: z.strictObject({ left: inset, right: inset, top: inset, bottom: inset }).optional(),
})
export type CellStyleInput = z.infer<typeof CellStyleInput>

const withCellBody = (cell: Element, change: (body: Element) => Element): Element => replaced(cell, ['a:txBody'], [change(child(cell, 'a:txBody') ?? emptyBody('a:txBody'))], order.cell)
export const withCellText = (cell: Element, text: string): Element => withCellBody(cell, (body) => replaceWhole(body, plainText(text)))
const anchors = { top: 't', middle: 'ctr', bottom: 'b' } as const, sides = [['left', 'a:lnL'], ['right', 'a:lnR'], ['top', 'a:lnT'], ['bottom', 'a:lnB']] as const
export function withCellStyle(cell: Element, style: CellStyleInput): Element {
  const body = child(cell, 'a:txBody') ?? emptyBody('a:txBody'), all = { from: 0, to: bodyText(body).length }, { text, paragraph } = style
  const worded = text === undefined ? body : changeRuns(body, all, (s) => withTextStyle(s, text)), laid = paragraph === undefined ? worded : changeParagraphs(worded, all, (s) => withParagraphStyle(s, paragraph))
  let settings = child(cell, 'a:tcPr') ?? element('a:tcPr')
  if (style.anchor !== undefined) settings = withAttributes(settings, { anchor: anchors[style.anchor] })
  if (style.margins !== undefined) for (const [name, value] of [['marL', style.margins.left], ['marR', style.margins.right], ['marT', style.margins.top], ['marB', style.margins.bottom]] as const) if (value !== undefined) settings = withAttributes(settings, { [name]: toUnits(value) })
  for (const [side, name] of sides) {
    const line = style.borders?.[side] ?? style.borders?.all
    if (line !== undefined) settings = withChild(settings, withLine(child(settings, name), line === 'none' ? line : { colour: { theme: 'dark1' }, width: 1, ...line }, name), order.cellSettings)
  }
  if (style.fill !== undefined) settings = withFill(settings, style.fill, order.cellSettings)
  return withChild(withChild(without(cell, 'a:tcPr'), laid, order.cell), settings, order.cell)
}

const ownerNamed = (table: Element, row: number, column: number): string => { const owner = ownersOf(table)[row]?.[column]; return owner === undefined ? 'its first cell' : `${columnLetters(owner.column + 1)}${owner.row + 1}` }
interface Written { readonly table: Element; readonly lost: readonly DeckChange[]; readonly linked: readonly DeckChange[] }
export function writtenCells(deck: DeckReader, place: Pick<Anchor, 'slide'> & Required<Pick<Anchor, 'shape'>> & { readonly table: Element }, range: CellRange, content: readonly (readonly CellContent[])[], context: Context): Written | Refusal<'invalid'> {
  const height = range.bottom - range.top + 1, width = range.right - range.left + 1, rows = rowIds(place.table), columns = columnIds(place.table), lost: DeckChange[] = [], linked: DeckChange[] = [], wrong: Refusal<'invalid'>[] = []
  if (content.length > height || content.some((row) => row.length > width)) return refuse('invalid', `The content is larger than the ${height} rows and ${width} columns of those cells`)
  const table = mapCells(place.table, (cell, y, x) => {
    const said = content[y - range.top]?.[x - range.left], row = rows[y], column = columns[x]
    if (y < range.top || x < range.left || said === undefined || said === null || row === undefined || column === undefined) return cell
    if (isCovered(cell)) { if (said !== '') wrong.push(refuse('invalid', `${columnLetters(x + 1)}${y + 1} is covered by a merged cell. Write to ${ownerNamed(place.table, y, x)}`)); return cell }
    const at = { slide: place.slide, shape: place.shape, cell: { row, column } }, instead = (next: Element): Element => { lost.push(...lostLinks(deck, at, child(cell, 'a:txBody'), child(next, 'a:txBody'))); return next }
    if (typeof said === 'string') return instead(withCellText(cell, said))
    const number = numberShown(context, anchorOf(at), said.linked)
    if (isRefusal(number)) { wrong.push(number); return cell }
    linked.push(number.change)
    return instead(withCellBody(withCellText(cell, ''), (body) => putInside(body, { from: 0, to: 0 }, number.field) ?? body))
  })
  return wrong[0] ?? { table, lost, linked }
}

export function tableChanges(deck: DeckReader, place: TablePlace, next: Element): readonly DeckChange[] {
  const transform = transformOf(place.shape.element), now = transform === undefined ? positionIn({ shapes: [place.shape.element], type: undefined }) ?? plain({ x: 0, y: 0, width: 0, height: 0 }) : readTransform(transform)
  const sum = (list: readonly Element[], name: string): number => list.reduce((total, e) => total + toPoints(numberAt(e, name) ?? 0), 0)
  const before = { width: sum(gridOf(place.table), 'w'), height: sum(rowsOf(place.table), 'h') }, after = { width: sum(gridOf(next), 'w'), height: sum(rowsOf(next), 'h') }
  const table = [pieceChange(place.slide.id, place.shape.id, 'table', next), ...movedAnchors(deck, place, place.table, next)]
  if (Math.abs(before.width - after.width) < 0.01 && Math.abs(before.height - after.height) < 0.01) return table
  return [...table, pieceChange(place.slide.id, place.shape.id, 'position', withPosition(transform, 'p:xfrm', { ...now, width: after.width, height: after.height }))]
}
export const widthOf = (table: Element): number => gridOf(table).reduce((total, e) => total + toPoints(numberAt(e, 'w') ?? 0), 0)
