import { inkOf, type Stroke } from '../model/slide-ink.ts'
import type { Clip } from '../model/media.ts'
import type { PathDetail } from '../model/motion-path.ts'
import { tableGrid, tableCell } from './table-grid.ts'
import { modelView } from '../model/model-view.ts'
import { shapePath, type ShapePath } from '../model/shape-path.ts'
import { diagramParts } from '../model/diagram-parts.ts'
import { morphInfo, type MorphTarget } from '../model/morph.ts'
import { navigationFor, type Navigation } from '../model/navigation.ts'
import { refuse, isRefusal, type CellReply, type Refusal, type Role } from '@office/core'
import { connectionSites, endpoints } from '../model/connector-ports.ts'
import { buildInfo, type BuildTiming, type Motion } from '../model/builds.ts'
import { bodyIn } from '../model/shape-body.ts'
import { anchorOf, shapeAddresses, slideAddress } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { child } from '@office/ooxml'
import { placeholderType, surroundings } from '../model/inherit.ts'
import { ownPosition } from '../model/moving.ts'
import { cropOf, type Crop } from '../model/picture.ts'
import { pictureAppearance, type PictureAppearance } from '../model/picture-bounds.ts'
import { pictureSource, type Rendition } from '../model/picture-media.ts'
import { onSlide, type ShapePosition } from '../model/position.ts'
import { notesOf } from '../model/notes.ts'
import { shapesRead } from '../model/reading-order.ts'
import { placeholderOf, shapesOn, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { bodyText } from '../model/text-body.ts'
import { shapePaint, type ShapePaint } from '../model/shape-paint.ts'
import { shapePlacement } from './shape-placement.ts'
import { hyperlinkTargets, type Hyperlink } from './hyperlink-targets.ts'
import { found } from './places.ts'
import { kindInWords, tableRows, wordsOf } from './shape-words.ts'

export interface TextEntry {
  readonly place: string
  readonly text: string
  readonly id: string
  readonly kind: string
  readonly description?: string
  readonly connectionSites?: ReturnType<typeof connectionSites>
  readonly shapePath?: ShapePath
  readonly tableGrid?: ReturnType<typeof tableGrid>
  readonly tableCell?: ReturnType<typeof tableCell>
  readonly model3d?: ReturnType<typeof modelView>
  readonly diagram?: import('../model/diagram-tree.ts').DiagramTree
  readonly shapePaint?: ShapePaint
  readonly shapePlacement?: ReturnType<typeof shapePlacement>
  readonly connector?: ReturnType<typeof endpoints>
  readonly picture?: {
    readonly crop: Crop
    readonly frame: ShapePosition
    readonly rendition: Rendition
    readonly effects: PictureAppearance
  }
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

function shapeEntry(
  deck: DeckReader,
  slide: SlideEntry,
  shape: ShapeView,
  original: boolean,
  place: string,
  inspect = false,
): TextEntry {
  const entry = {
    place,
    id: anchorOf({ slide, shape }),
    kind: kindInWords(shape),
    text: wordsOf(deck, slide, shape, original),
    ...(!original && inspect ? hyperlinkTargets(deck, shape) : {}),
    ...(!original && inspect ? navigationFor(deck, shape.element) : {}),
    ...(!original && inspect ? morphInfo(deck, slide, shape) : {}),
    ...(!original && inspect && shape.description !== '' ? { description: shape.description } : {}),
  }
  if (original) return entry
  if (!inspect && shape.kind !== 'picture') return entry
  const around = surroundings(deck, slide.path)
  const position = around === undefined ? undefined : ownPosition(around, shape.shown)
  if (position === undefined || around === undefined) return entry
  const frame = onSlide(position, shape.groups)
  const painted =
    inspect && (shape.kind === 'shape' || shape.kind === 'text' || shape.kind === 'line')
      ? { shapePaint: shapePaint(around, shape) }
      : {}
  const grid = inspect && shape.kind === 'table' ? tableGrid(shape.shown) : undefined
  const model3d = inspect && shape.kind === 'kept' ? modelView(deck, shape) : undefined
  const polygon = inspect ? shapePath(shape) : undefined
  const diagram = inspect && shape.kind === 'kept' ? diagramParts(deck, slide, shape.shown)?.tree : undefined
  const placed = inspect
    ? {
        ...entry,
        ...painted,
        ...(polygon ? { shapePath: polygon } : {}),
        ...(grid ? { tableGrid: grid } : {}),
        ...(model3d ? { model3d } : {}),
        ...(diagram ? { diagram } : {}),
        shapePlacement: shapePlacement(slide, around.slide, shape, frame),
      }
    : entry
  if (shape.kind === 'line')
    return { ...placed, connector: endpoints(slide, shapesOn(around.slide), shape.shown, frame) }
  const sites = inspect ? connectionSites(shape, frame) : []
  const inspected = sites.length === 0 ? placed : { ...placed, connectionSites: sites }
  if (shape.kind !== 'picture') return inspected
  const fill = child(shape.shown, 'p:blipFill')
  return {
    ...inspected,
    picture: {
      crop: cropOf(fill),
      rendition: pictureSource(deck, fill).rendition,
      frame,
      effects: pictureAppearance(shape.shown, around, frame),
    },
  }
}
function ofShape(
  deck: DeckReader,
  slide: SlideEntry,
  shape: ShapeView,
  original: boolean,
  address: string,
): readonly TextEntry[] {
  const entry = shapeEntry(deck, slide, shape, original, address)
  return entry.text === '' &&
    placeholderOf(shape.shown) === undefined &&
    shape.kind !== 'picture' &&
    shape.kind !== 'kept'
    ? []
    : [entry]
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
  const addressFor = shapeAddresses(deck, slide)
  return [
    ...(original ? shapesOn : shapesRead)(deck.tree(slide.path))
      .filter((s) => !isFooter(s))
      .flatMap((shape) => ofShape(deck, slide, shape, original, addressFor(shape))),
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
    const target = original ? undefined : tableCell(deck, slide.path, shape.shown, cell)
    return {
      text: [
        {
          place: address,
          id: anchorOf(at),
          kind: 'table cell',
          text,
          ...(original ? {} : hyperlinkTargets(deck, shape, cell)),
          ...(target ? { tableCell: target } : {}),
        },
      ],
      cells: [[typed(text)]],
      range: address,
    }
  }
  const addressFor = shapeAddresses(deck, slide),
    inside =
      shape.kind === 'group'
        ? shapesOn(deck.tree(slide.path))
            .filter((s) => s.groups.includes(shape.element))
            .flatMap((s) => ofShape(deck, slide, s, original, addressFor(s)))
        : []
  const ink = inkOf(deck, shape)
  const text = [
    {
      ...shapeEntry(deck, slide, shape, original, address, true),
      ...(ink === undefined ? {} : { ink }),
      ...(original ? {} : buildInfo(deck, slide, shape, seesNotes(role), atMs)),
    },
    ...inside,
  ]
  return shape.kind === 'table'
    ? { text, cells: tableRows(shape).map((row) => row.map(typed)), range: address }
    : { text }
}
