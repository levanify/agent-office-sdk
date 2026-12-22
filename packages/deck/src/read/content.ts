import { inkOf, type Stroke } from '../model/slide-ink.ts'
import type { Clip } from '../model/media.ts'
import { morphInfo, type MorphTarget } from '../model/morph.ts'
import type { PathDetail } from '../model/motion-path.ts'
import { buildInfo, type BuildTiming, type Motion } from '../model/builds.ts'
import { navigationFor, type Navigation } from '../model/navigation.ts'
import { refuse, isRefusal, type CellReply, type Refusal, type Role } from '@office/core'
import { bodyIn } from '../model/shape-body.ts'
import { anchorOf, shapeAddress, slideAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { placeholderType } from '../model/inherit.ts'
import { notesOf } from '../model/notes.ts'
import { placeholderOf, shapesOn, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { bodyText } from '../model/text-body.ts'
import { hyperlinkTargets, type Hyperlink } from './hyperlink-targets.ts'
import { found } from './places.ts'
import { kindInWords, tableRows, wordsOf } from './shape-words.ts'

export interface TextEntry {
  readonly place: string
  readonly text: string
  readonly id: string
  readonly kind: string
  readonly morph?: MorphTarget
  readonly media?: Clip
  readonly ink?: readonly Stroke[]
  readonly builds?: readonly BuildTiming[]
  readonly motion?: Motion
  readonly motionPath?: PathDetail
  readonly navigation?: Navigation
  readonly hyperlinks?: readonly Hyperlink[]
}
export interface Content {
  readonly text: readonly TextEntry[]
  readonly cells?: readonly (readonly CellReply[])[]
  readonly range?: string
}
export const seesNotes = (role: Role): boolean => role === 'editor' || role === 'owner'
const typed = (value: string): CellReply => ({ state: 'typed', value })

function ofShape(deck: DeckReader, slide: SlideEntry, shape: ShapeView, original: boolean): readonly TextEntry[] {
  const text = wordsOf(deck, slide, shape, original),
    kind = kindInWords(shape)
  return text === '' && placeholderOf(shape.shown) === undefined && shape.kind !== 'picture' && shape.kind !== 'kept'
    ? []
    : [{ place: shapeAddress(deck, slide, shape), id: anchorOf({ slide, shape }), kind, text }]
}
function ofNotes(deck: DeckReader, slide: SlideEntry, role: Role): readonly TextEntry[] {
  const text = seesNotes(role) ? notesOf(deck, slide.path) : ''
  return text === ''
    ? []
    : [{ place: `${slideAddress(deck, slide)}/Notes`, id: `${slide.id}/notes`, kind: 'speaker notes', text }]
}
const automatic: ReadonlySet<string> = new Set(['dt', 'ftr', 'sldNum'])
const isFooter = (shape: ShapeView): boolean => {
  const holder = placeholderOf(shape.shown)
  return holder !== undefined && automatic.has(placeholderType(holder))
}
export function slideText(deck: DeckReader, slide: SlideEntry, role: Role, original = false): readonly TextEntry[] {
  return [
    ...shapesOn(deck.tree(slide.path))
      .filter((s) => !isFooter(s))
      .flatMap((shape) => ofShape(deck, slide, shape, original)),
    ...ofNotes(deck, slide, role),
  ]
}
export function contentOf(
  deck: DeckReader,
  place: string | undefined,
  role: Role,
  original = false,
): Content | Refusal<'invalid'> {
  if (place === undefined) return { text: deck.slides.flatMap((slide) => slideText(deck, slide, role, original)) }
  const direct = found(deck, place)
  const seek = isRefusal(direct) && !original ? /^(.+)\/at (\d{1,12}) ms$/i.exec(place) : undefined
  const at = seek?.[1] === undefined ? direct : found(deck, seek[1])
  if (isRefusal(at)) return at
  const atMs = seek?.[2] === undefined ? undefined : Number(seek[2])
  if (atMs !== undefined && (at.shape === undefined || at.cell !== undefined || at.mark !== undefined))
    return isRefusal(direct) ? direct : refuse('invalid', 'Choose a shape to inspect')
  const { slide, shape, cell, notes } = at
  if (notes === true) return { text: ofNotes(deck, slide, role) }
  if (shape === undefined) return { text: slideText(deck, slide, role, original) }
  const address = deck.addressOf(anchorOf(at)) ?? place
  if (cell !== undefined) {
    const text = bodyText(bodyIn(shape, cell))
    return {
      text: [
        {
          place: address,
          id: anchorOf(at),
          kind: 'table cell',
          text,
          ...(original ? {} : hyperlinkTargets(deck, shape, cell)),
        },
      ],
      cells: [[typed(text)]],
      range: address,
    }
  }
  const inside =
    shape.kind === 'group'
      ? shapesOn(deck.tree(slide.path))
          .filter((s) => s.groups.includes(shape.element))
          .flatMap((s) => ofShape(deck, slide, s, original))
      : []
  const ink = inkOf(deck, shape)
  const text = [
    {
      ...(ink === undefined ? {} : { ink }),
      place: address,
      id: anchorOf({ slide, shape }),
      kind: kindInWords(shape),
      text: wordsOf(deck, slide, shape, original),
      ...(original ? {} : hyperlinkTargets(deck, shape)),
      ...(original ? {} : navigationFor(deck, shape.element)),
      ...(original ? {} : morphInfo(deck, slide, shape)),
      ...(original ? {} : buildInfo(deck, slide, shape, seesNotes(role), atMs)),
    },
    ...inside,
  ]
  return shape.kind === 'table'
    ? { text, cells: tableRows(shape).map((row) => row.map(typed)), range: address }
    : { text }
}
