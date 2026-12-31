import { Schema } from 'effect'
import {
  taking,
  Amount,
  UserText,
  isRefusal,
  refuse,
  some,
  type Context,
  type NonEmpty,
  type RawEdit,
  type Refusal,
} from '@office/core'
import { citedLater, eachCitedAgain, linksAgain } from '@office/draw'
import { element, type Element } from '@office/ooxml'
import { anchorOf, findPlace, shapeAddress, slideAddress, type Anchor, type Found } from './address.ts'
import { cellPlace } from './cells.ts'
import { bodyIn } from './shape-body.ts'
import type { DeckChange, DeckChanges, Stayed } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { SlideId, ShapeId } from './ids.ts'
import { marksIn } from './link-fields.ts'
import { withNeighbours } from './neighbours.ts'
import { ownerOf } from './cell-owner.ts'
import { isCovered } from './table-cells.ts'
import { order } from './order.data.ts'
import { keptXml } from './parts.ts'
import { replaced } from './pieces.ts'
import { shapesOn, type ShapeView } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { withChangedText } from './read-body.ts'
import { tableIn } from './table-ids.ts'

export const At = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000))
export const Where = Schema.Union([
  Schema.Literal('start'),
  Schema.Literal('end'),
  taking({ after: At }),
  taking({ before: At }),
]).annotate({ description: '"start", "end", { "after": "Slide 3" } or { "before": "Slide 3" }' })
export type Where = typeof Where.Type
type Invalid = Refusal<'invalid'>

export function slideAt(deck: DeckReader, address: string): SlideEntry | Invalid {
  return (
    findPlace(deck, address)?.slide ??
    refuse('invalid', `There is no "${address}". This deck has ${deck.slides.length} slides`)
  )
}
export function slidesAt(deck: DeckReader, addresses: readonly string[]): NonEmpty<SlideEntry> | Invalid {
  const found: SlideEntry[] = []
  for (const address of addresses) {
    const slide = slideAt(deck, address)
    if (isRefusal(slide)) return slide
    if (found.some((s) => s.id === slide.id)) return refuse('invalid', `${address} is named twice`)
    found.push(slide)
  }
  return some(found) ?? refuse('invalid', 'Name at least one slide')
}
export function afterWhat(
  deck: DeckReader,
  where: Where,
  moving: ReadonlySet<string> = new Set(),
): SlideId | 'start' | 'end' | Invalid {
  const rest = deck.slides.filter((s) => !moving.has(s.id))
  if (where === 'start') return 'start'
  if (where === 'end') return rest.at(-1)?.id ?? 'start'
  const slide = slideAt(deck, 'after' in where ? where.after : where.before)
  if (isRefusal(slide)) return slide
  let index = deck.slides.findIndex((s) => s.id === slide.id) + ('after' in where ? 0 : -1)
  while (index >= 0 && moving.has(deck.slides[index]?.id ?? '')) index--
  return deck.slides[index]?.id ?? 'start'
}

export interface FoundShape {
  readonly slide: SlideEntry
  readonly shape: ShapeView
  readonly found: Found
}
export function shapeAtAddress(deck: DeckReader, address: string): FoundShape | Invalid {
  const found = findPlace(deck, address)
  if (found?.shape !== undefined) return { slide: found.slide, shape: found.shape, found }
  const slide = found?.slide ?? findPlace(deck, address.split('/')[0] ?? '')?.slide
  if (slide === undefined)
    return refuse('invalid', `There is no "${address}". This deck has ${deck.slides.length} slides`)
  const names = shapesOn(deck.tree(slide.path))
    .map((s) => shapeAddress(deck, slide, s))
    .slice(0, 30)
  return refuse('invalid', `There is no shape "${address}". ${slideAddress(deck, slide)} has: ${names.join(', ')}`)
}
export function shapesAt(deck: DeckReader, addresses: readonly string[]): NonEmpty<FoundShape> | Invalid {
  const found: FoundShape[] = []
  for (const address of addresses) {
    const shape = shapeAtAddress(deck, address)
    if (isRefusal(shape)) return shape
    if (found.some((s) => s.shape.id === shape.shape.id)) return refuse('invalid', `${address} is named twice`)
    found.push(shape)
  }
  return some(found) ?? refuse('invalid', 'Name at least one shape')
}

export interface TextPlace extends FoundShape {
  readonly body: Element
}
export function textAt(deck: DeckReader, address: string): TextPlace | Invalid {
  const place = shapeAtAddress(deck, address)
  if (isRefusal(place)) return place
  const { cell } = place.found,
    table = tableIn(place.shape.shown),
    owner =
      cell === undefined || table === undefined || !isCovered(cellPlace(table, cell)?.element)
        ? undefined
        : ownerOf(table, cell)
  if (owner !== undefined)
    return refuse(
      'invalid',
      `${address} is covered by a merged cell. Write to ${deck.addressOf(anchorOf({ slide: place.slide, shape: place.shape, cell: owner })) ?? 'its first cell'}`,
    )
  const body = bodyIn(place.shape, cell)
  return body !== undefined
    ? { ...place, body }
    : refuse(
        'invalid',
        place.shape.kind === 'table'
          ? `${address} is a table. Name a cell, such as ${address}/B2`
          : `${address} is a ${place.shape.kind} and holds no text of its own`,
      )
}
export function bodyChange(place: Pick<TextPlace, 'slide' | 'shape' | 'found'>, body: Element): DeckChange {
  const common = { kind: 'shapePiece', slide: place.slide.id, shape: place.shape.id } as const,
    { cell } = place.found
  if (cell === undefined)
    return { ...common, piece: 'text', xml: keptXml(element('piece', {}, [withChangedText(body)])) }
  const table = tableIn(place.shape.shown),
    here = table === undefined ? undefined : cellPlace(table, cell)
  return {
    ...common,
    piece: 'cell',
    cell,
    xml: keptXml(element('piece', {}, [replaced(here?.element ?? element('a:tc'), ['a:txBody'], [body], order.cell)])),
  }
}

export function lostLinks(
  deck: DeckReader,
  place: Anchor,
  before: Element | undefined,
  after: Element | undefined,
): readonly DeckChange[] {
  const here = anchorOf({
      slide: place.slide,
      ...(place.shape === undefined ? {} : { shape: place.shape }),
      ...(place.cell === undefined ? {} : { cell: place.cell }),
    }),
    gone = marksIn(before).filter((m) => !marksIn(after).includes(m))
  return deck.margin.links
    .filter((l) => l.kind === 'derived_from' && (l.at === here || gone.some((m) => l.at === `${here}/${m}`)))
    .map((l) => ({ kind: 'link', id: l.id }))
}
const holderOf = (anchor: string): string =>
  anchor
    .split('/')
    .filter((part) => !part.startsWith('t_'))
    .join('/')
export function keepsLinks(
  deck: DeckReader,
  lost: readonly DeckChange[],
  may: boolean | undefined,
  { linked = [], later }: { readonly linked?: readonly DeckChange[]; readonly later?: readonly RawEdit[] | undefined },
): Invalid | undefined {
  if (lost.length === 0 || may === true) return undefined
  const ids = new Set(lost.flatMap((c) => (c.kind === 'link' ? [c.id] : []))),
    gone = deck.margin.links.filter((l) => ids.has(l.id)).map((l) => holderOf(l.at)),
    stay = deck.margin.links.filter((l) => !ids.has(l.id) && gone.includes(holderOf(l.at)))
  const cited = citedLater(later, stay).flatMap((at) => deck.anchorFor(at) ?? [])
  const again = [
    ...linked.flatMap((c) => (c.kind === 'link' && c.link !== undefined ? [c.link.at] : [])),
    ...cited,
  ].map(holderOf)
  return eachCitedAgain(gone, again, (lostAt, at) => lostAt === at) ? undefined : refuse('invalid', linksAgain)
}

const clean = (text: string): string => text.replace(/[^0-9A-Za-z]/g, '')
export const newShapeId = (context: Pick<Context, 'ids'>): ShapeId =>
  Schema.decodeUnknownSync(ShapeId)(`s_${clean(context.ids.next())}`)
export const newSlideId = (context: Pick<Context, 'ids'>): SlideId =>
  Schema.decodeUnknownSync(SlideId)(`p_${clean(context.ids.next())}`)
export const newName = (context: Pick<Context, 'ids'>): string => clean(context.ids.next())
export const changes = (deck: DeckReader, list: readonly DeckChange[], count?: number): DeckChanges => ({
  changes: withNeighbours(deck, list),
  ...(count === undefined ? {} : { count: Schema.decodeUnknownSync(Amount)(count) }),
})
export const withStayed = (made: DeckChanges, stayed: readonly Stayed[]): DeckChanges =>
  stayed.length === 0 ? made : { ...made, stayed }
export const path = (text: string): UserText => Schema.decodeUnknownSync(UserText)(text)
