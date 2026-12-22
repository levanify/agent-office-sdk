import {
  basicFrameEngine,
  copyBoard,
  presentationFrameEngine,
  frameEngineFor,
  frameInWorld,
  scene,
  spatialIndex,
  viewport,
  viewportAt,
  type BoardReader,
  type Viewport,
} from '@office/board'
import { atLeast, isRefusal, placeFrom, refuse, type Place, type Refusal } from '@office/core'
import { powerPoint } from './board-powerpoint.ts'
import { freshId, printOfContent } from '../store/together/transaction.ts'
import { serve, type Served } from '../artifacts/open-file.ts'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'

type WorldFrame = NonNullable<ReturnType<typeof frameInWorld>>
function objectOf({
  id,
  label,
  x,
  y,
  width,
  height,
  parent,
  clip,
  locked,
  local,
  paint,
  style,
  hidden,
  artwork,
}: WorldFrame) {
  return {
    id,
    place: placeFrom(id),
    kind: 'frame',
    text: label,
    frame: {
      x,
      y,
      width,
      height,
      parent,
      clip,
      locked,
      local,
      paint: paint === null ? null : { ...paint },
      ...(style === undefined ? {} : { style: { ...style } }),
      ...(hidden === true ? { hidden } : {}),
      ...(artwork?.kind === 'picture'
        ? { picture: { type: artwork.type, across: artwork.across, down: artwork.down } }
        : {}),
      ...(artwork?.kind === 'ink'
        ? { ink: { colour: artwork.colour, width: artwork.width, count: artwork.samples.length } }
        : {}),
    },
  }
}
function objects(board: BoardReader, place?: string) {
  if (place === undefined) return scene(board).map(objectOf)
  const frame = frameInWorld(board, place)
  return frame === undefined ? [] : [objectOf(frame)]
}
type FrameObject = ReturnType<typeof objects>[number]
function content(board: BoardReader, item: FrameObject) {
  const art = board.frames.get(item.id)?.artwork
  return art === undefined ? [item.text, item.frame] : [item.text, item.frame, printOfContent(art)]
}
function withSamples(board: BoardReader, item: FrameObject) {
  const art = board.frames.get(item.id)?.artwork
  if (!item.frame.ink || art?.kind !== 'ink') return item
  return {
    ...item,
    frame: {
      ...item.frame,
      ink: { ...item.frame.ink, samples: art.samples.map(({ x, y, pressure }) => ({ x, y, pressure })) },
    },
  }
}
function frameSnapshot(state: BoardReader, title = state.title) {
  return presentationFrameEngine.save({
    title,
    template: state.template,
    frames: state.frames,
    edges: state.edges,
    children: state.children,
    margin: state.margin,
    anchorFor: state.anchorFor,
    addressOf: state.addressOf,
  })
}
function indexed(board: BoardReader) {
  return new Map<string, FrameObject>(objects(board).map((item) => [item.id, item]))
}
function inView(board: BoardReader, view: Viewport): FrameObject[] | Refusal {
  const frames = scene(board)
  const index = spatialIndex(
    frames.flatMap(({ id, paint }) =>
      paint === null
        ? []
        : [
            {
              id,
              x: paint.left,
              y: paint.top,
              width: paint.right - paint.left,
              height: paint.bottom - paint.top,
            },
          ],
    ),
  )
  if (isRefusal(index)) return index
  const visible = new Set(index.visible(view).map((item) => item.id))
  return frames.filter((frame) => visible.has(frame.id)).map(objectOf)
}

function viewportNote(): string {
  const example = viewport({ center: { x: 0, y: 0 }, width: 800, height: 600, zoom: 1 })
  if (isRefusal(example)) throw new Error(example.message)
  return (
    'Viewers can fetch a private Board region. Use a world center, width and height in pixels and zoom in pixels per world unit. Add the file ID to ' +
    JSON.stringify(example.request)
  )
}

function read(board: BoardReader, ask: ReadAsk, layout: boolean): ReadPart | Refusal {
  if (ask.split !== undefined || ask.duplicates !== undefined || ask.filterView !== undefined || ask.find !== undefined)
    return refuse('invalid', 'Use spreadsheet filters on a spreadsheet')
  if (ask.what === 'comments' || ask.what === 'trace')
    return refuse('unsupported', 'Read frame objects, labels or the outline')
  const view = viewportAt(ask.place)
  if (isRefusal(view)) return view
  if (view !== undefined && ask.what !== 'object') return refuse('invalid', 'Use an object read for a Board viewport')
  const selected = view === undefined ? objects(board, ask.place) : inView(board, view)
  if (isRefusal(selected)) return selected
  if (view === undefined && ask.place !== undefined && selected.length === 0)
    return refuse('deleted', 'Choose a frame ID from the outline')
  const from = Number(ask.after ?? 0)
  if (!Number.isSafeInteger(from) || from < 0 || from > selected.length)
    return refuse('invalid', 'Use the previous page continuation')
  const page = selected.slice(from, from + ask.limit),
    end = from + page.length
  const more = {
    marks: new Map(page.map((item) => [item.place, printOfContent(content(board, item))])),
    ...(end < selected.length ? { next: String(end) } : {}),
  }
  if (ask.what === 'outline')
    return {
      ...more,
      notes: [
        (board.template === undefined
          ? 'Publish a private template with create, type board, from this file ID and boardTemplate containing tags. '
          : 'Read-only template. Use create with type board and from this file ID to make an editable copy. ') +
          (layout
            ? 'Download selected visible roots as PowerPoint using format office and place board.pptx:1:b_1,b_2. Substitute scale in slide points per world unit and the ordered root IDs. '
            : '') +
          viewportNote(),
        ...(board.template === undefined ? [] : ['board.template:' + JSON.stringify(board.template)]),
      ],
      outline: page.map(({ id, place, text, frame: { parent } }) => ({
        id,
        place,
        title: text,
        ...(parent === null ? {} : { parent }),
      })),
    }
  if (ask.what === 'object')
    return {
      ...more,
      objects: ask.place !== undefined && view === undefined ? page.map((item) => withSamples(board, item)) : page,
    }
  return { ...more, text: page.map(({ id, place, text }) => ({ id, place, text })) }
}
function differences(before: BoardReader, after: BoardReader) {
  const left = indexed(before),
    right = indexed(after)
  return [...new Set([...left.keys(), ...right.keys()])].flatMap((place) => {
    const a = left.get(place),
      b = right.get(place),
      textBefore = a === undefined ? undefined : JSON.stringify(content(before, a)),
      textAfter = b === undefined ? undefined : JSON.stringify(content(after, b))
    return textBefore === textAfter
      ? []
      : [
          {
            place,
            ...(textBefore === undefined ? {} : { textBefore }),
            ...(textAfter === undefined ? {} : { textAfter }),
          },
        ]
  })
}
function address(board: BoardReader, key: string) {
  return board.anchorFor(key) === undefined || key.includes('/') ? undefined : placeFrom(key)
}
function root(place: Place) {
  return place.split('/')[0] ?? ''
}
export function boardFrames({
  layout = false,
  allow,
}: { readonly layout?: boolean; readonly allow?: (name: string) => boolean } = {}): Served<'board'> {
  if (typeof layout !== 'boolean') throw new TypeError('Board layout must be a boolean')
  const core = !layout ? basicFrameEngine : allow === undefined ? presentationFrameEngine : frameEngineFor(allow)
  return serve({
    name: 'board',
    core,
    common: core.edits.map((edit) => edit.name),
    read: (board, ask) => read(board, ask, layout),
    ...(layout ? { exportSelection: powerPoint } : {}),
    differences,
    placeOf: address,
    shownAt: (board, place) => address(board, root(place)),
    marks: (board) => (place) => {
      const current = frameInWorld(board, root(place))
      return current === undefined ? undefined : printOfContent(content(board, objectOf(current)))
    },
    searchEntries: (board) => [
      ...(board.template === undefined
        ? []
        : [
            {
              place: 'board.template',
              shownAt: board.frames.keys().next().value ?? 'board.template',
              title: '',
              text: ['Board template', ...board.template.tags].join(' '),
              role: 'viewer' as const,
            },
          ]),
      ...Array.from(board.frames.values(), ({ id, label }) => ({
        place: id,
        shownAt: id,
        title: '',
        text: label,
        role: 'viewer' as const,
      })),
    ],
    changed: (board, recorded, { most }) => {
      const ids = new Set(recorded.touched.flatMap((t) => ('writes' in t ? [root(t.writes)] : [])))
      const written = [...ids].flatMap((id) => objects(board, id))
      const places = written
        .slice(0, most)
        .map(({ place, text }) => ({ place, text, shownAt: place, wrote: true as const }))
      return {
        places,
        errors: [],
        notWritten: new Set<string>(),
        notes: written.length > most ? [`${written.length - most} more frames changed`] : [],
      }
    },
    snapshotFor: (board, _role, _cut, title) => frameSnapshot(board, title),
    copy: (board, of) =>
      copyBoard(presentationFrameEngine.save(board), of.title ?? board.title, () => freshId('b'), of.boardTemplate),
    guarded: () => [],
    withoutNumbers: () => [],
    changeFor: (recorded, role) => (atLeast(role, 'editor') ? recorded : 'open it again'),
  })
}
