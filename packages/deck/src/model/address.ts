import { Result, Schema } from 'effect'
import { readAs, UserText, type Gap, type Place } from '@office/core'
import { bodyIn } from './shape-body.ts'
import type { DeckReader } from './deck.ts'
import { ShapeId, SlideId, TableColumnId, TableRowId } from './ids.ts'
import { marksIn } from './link-fields.ts'
import { shapeOn, shapesOn, type ShapeView } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { columnIds, rowIds, tableIn } from './table-ids.ts'

export interface CellPlace {
  readonly row: TableRowId
  readonly column: TableColumnId
}
export interface Found {
  readonly slide: SlideEntry
  readonly shape?: ShapeView
  readonly cell?: CellPlace
  readonly notes?: true
  readonly mark?: string
}
type Within = Pick<DeckReader, 'slides' | 'tree'>

function slideNamed(deck: Within, name: string): SlideEntry | undefined {
  const number = /^\s*slide\s+(\d+)\s*$/i.exec(name)?.[1],
    byId = readAs(SlideId, name)
  return number !== undefined
    ? deck.slides[Number(number) - 1]
    : Result.isSuccess(byId)
      ? deck.slides.find((s) => s.id === byId.success)
      : undefined
}
function shapeNamed(shapes: readonly ShapeView[], name: string): ShapeView | undefined {
  const same = shapes.filter((s) => s.id === name || s.name === name),
    loose = same.length > 0 ? same : shapes.filter((s) => s.name.toLowerCase() === name.toLowerCase())
  return loose.length === 1 ? loose[0] : undefined
}
export function columnLetters(number: number): string {
  let text = '',
    n = number
  while (n > 0) {
    text = String.fromCharCode(65 + ((n - 1) % 26)) + text
    n = Math.floor((n - 1) / 26)
  }
  return text
}
export function cellNamed(shape: ShapeView, name: string): CellPlace | undefined {
  const table = tableIn(shape.shown),
    read = /^([A-Za-z]{1,3})(\d{1,5})$/.exec(name)
  if (table === undefined || read === null) return undefined
  const letter = Array.from((read[1] ?? '').toUpperCase()).reduce((sum, c) => sum * 26 + c.charCodeAt(0) - 64, 0)
  const row = rowIds(table)[Number(read[2]) - 1],
    column = columnIds(table)[letter - 1]
  return row === undefined || column === undefined ? undefined : { row, column }
}

export function findPlace(deck: Within, address: string): Found | undefined {
  const [first = '', ...rest] = address.split('/'),
    alone = readAs(ShapeId, first)
  if (Result.isSuccess(alone)) {
    for (const slide of deck.slides) {
      const shape = shapeOn(deck.tree(slide.path), alone.success)
      if (shape !== undefined) return inShape(slide, shape, rest)
    }
    return undefined
  }
  const slide = slideNamed(deck, first)
  if (slide === undefined || rest.length === 0) return slide === undefined ? undefined : { slide }
  if (rest.length === 1 && rest[0]?.toLowerCase() === 'notes') return { slide, notes: true }
  const shapes = shapesOn(deck.tree(slide.path)),
    whole = shapeNamed(shapes, rest.join('/'))
  if (whole !== undefined) return { slide, shape: whole }
  for (let parts = rest.length - 1; parts > 0; parts--) {
    const shape = shapeNamed(shapes, rest.slice(0, parts).join('/'))
    if (shape !== undefined) return inShape(slide, shape, rest.slice(parts))
  }
  return undefined
}
function inShape(slide: SlideEntry, shape: ShapeView, rest: readonly string[]): Found | undefined {
  const [part, more, last] = rest
  if (part === undefined) return { slide, shape }
  const markOf = (text: string | undefined, cell?: CellPlace) => {
    const number = /^link (\d+)$/i.exec(text ?? '')?.[1],
      mark = number === undefined ? text : marksIn(bodyIn(shape, cell))[Number(number) - 1]
    return mark !== undefined && /^t_[0-9a-f]{32}$/.test(mark) ? { mark } : undefined
  }
  const row = readAs(TableRowId, part),
    column = readAs(TableColumnId, more)
  if (Result.isSuccess(row) && Result.isSuccess(column))
    return {
      slide,
      shape,
      cell: { row: row.success, column: column.success },
      ...markOf(last, { row: row.success, column: column.success }),
    }
  const mark = markOf(part)
  if (mark !== undefined) return { slide, shape, ...mark }
  const cell = cellNamed(shape, part)
  return cell === undefined ? undefined : { slide, shape, cell, ...markOf(more, cell) }
}
export interface Anchor {
  readonly slide: Pick<SlideEntry, 'id'>
  readonly shape?: Pick<ShapeView, 'id'>
  readonly cell?: CellPlace
  readonly notes?: true
  readonly mark?: string
}
export const anchorOf = (found: Anchor): UserText =>
  Schema.decodeUnknownSync(UserText)(
    [
      found.slide.id,
      ...(found.notes === true ? ['notes'] : []),
      ...(found.shape === undefined ? [] : [found.shape.id]),
      ...(found.cell === undefined ? [] : [found.cell.row, found.cell.column]),
      ...(found.mark === undefined ? [] : [found.mark]),
    ].join('/'),
  )
export function anchorFor(deck: Within, address: string): UserText | undefined {
  const found = findPlace(deck, address)
  return found === undefined ? undefined : anchorOf(found)
}

export interface Anchored {
  readonly slide: SlideEntry
  readonly shape: ShapeView | undefined
  readonly cell: CellPlace | undefined
  readonly mark: string | undefined
  readonly notes: boolean
}
export function placeAt(
  deck: Within,
  anchor: string,
  shapeIn = (slide: SlideEntry, id: ShapeId): ShapeView | undefined => shapeOn(deck.tree(slide.path), id),
): Anchored | undefined {
  const parts = anchor.split('/'),
    slide = deck.slides.find((s) => s.id === parts[0])
  if (slide === undefined) return undefined
  const id = readAs(ShapeId, parts[1]),
    shape = Result.isSuccess(id) ? shapeIn(slide, id.success) : undefined
  if (Result.isSuccess(id) && shape === undefined) return undefined
  const row = readAs(TableRowId, parts[2]),
    column = readAs(TableColumnId, parts[3]),
    mark = parts.find((p) => p.startsWith('t_'))
  return {
    slide,
    shape,
    cell: Result.isSuccess(row) && Result.isSuccess(column) ? { row: row.success, column: column.success } : undefined,
    mark,
    notes: parts[1] === 'notes',
  }
}
export const slideAddress = (deck: Within, slide: SlideEntry): string =>
  `Slide ${deck.slides.findIndex((s) => s.id === slide.id) + 1}`
export function shapeAddresses(deck: Within, slide: SlideEntry): (shape: ShapeView) => string {
  const at = slideAddress(deck, slide),
    named = new Map<string, number>()
  for (const { name } of shapesOn(deck.tree(slide.path)))
    named.set(name.toLowerCase(), (named.get(name.toLowerCase()) ?? 0) + 1)
  return ({ id, name }) => {
    const unclear =
      name === '' || name.includes('/') || name.toLowerCase() === 'notes' || (named.get(name.toLowerCase()) ?? 0) > 1
    return `${at}/${unclear ? id : name}`
  }
}
export const shapeAddress = (deck: Within, slide: SlideEntry, shape: ShapeView): string =>
  shapeAddresses(deck, slide)(shape)
export function addressOf(deck: Within, anchor: string): string | undefined {
  const place = placeAt(deck, anchor)
  if (place === undefined) return undefined
  if (place.shape === undefined)
    return place.notes ? `${slideAddress(deck, place.slide)}/Notes` : slideAddress(deck, place.slide)
  const whole = shapeAddress(deck, place.slide, place.shape),
    number = place.mark === undefined ? 0 : marksIn(bodyIn(place.shape, place.cell)).indexOf(place.mark) + 1,
    mark = place.mark === undefined ? '' : `/${number === 0 ? place.mark : `link ${number}`}`
  if (place.cell === undefined) return `${whole}${mark}`
  const table = tableIn(place.shape.shown)
  if (table === undefined) return undefined
  const row = rowIds(table).indexOf(place.cell.row),
    column = columnIds(table).indexOf(place.cell.column)
  return row < 0 || column < 0 ? undefined : `${whole}/${columnLetters(column + 1)}${row + 1}${mark}`
}
const within = (inner: string, outer: string): boolean => inner === outer || inner.startsWith(`${outer}/`)
const piece = (place: string): string => {
  const [slide, shape, third = '', ...rest] = place.split('/'),
    holder = third.startsWith('w_') ? 'table/' : third.startsWith('t_') ? 'text/' : undefined
  return holder === undefined ? place : `${slide}/${shape}/${holder}${[third, ...rest].join('/')}`
}
export function overlaps(_deck: DeckReader, a: Place | Gap, b: Place): boolean {
  if (typeof a !== 'string') return false
  const one = piece(a),
    two = piece(b)
  return within(one, two) || within(two, one)
}
