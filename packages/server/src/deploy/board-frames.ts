import {
  ancestry,
  basicFrameEngine,
  copyBoard,
  connectorAt,
  mapNodes,
  mapDiagram,
  routeEach,
  type Connector,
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
import { importPages } from './board-import-pages.ts'
import { boardPageEdits, atLeast, isRefusal, placeFrom, refuse, type Place, type Refusal } from '@office/core'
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
  noteOwner,
  branches,
  binding,
  calendar,
  entity,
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
      ...(calendar === undefined ? {} : { calendarKind: calendar.kind }),
      ...(binding === undefined ? {} : { binding: { ...binding, fields: [...binding.fields] } }),
      ...(entity === undefined ? {} : { entity }),
      ...(branches === undefined ? {} : { mindMap: { count: branches.length } }),
      ...(noteOwner === undefined ? {} : { noteOwner }),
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
function connector({ id, label, from, to, semantic }: Connector) {
  return {
    id,
    place: placeFrom(id),
    kind: 'connector',
    text: label,
    edge: { ...(semantic === undefined ? {} : { semantic: { ...semantic } }), from: { ...from }, to: { ...to } },
  }
}
type FrameObject = ReturnType<typeof objectOf>
type Item = FrameObject | ReturnType<typeof connector>
function at(board: BoardReader, place: string): Item | undefined {
  const edge = connectorAt(board, place)
  if (edge !== undefined) return connector(edge)
  const frame = frameInWorld(board, place)
  return frame === undefined ? undefined : objectOf(frame)
}
function objects(board: BoardReader, place?: string): Item[] {
  if (place === undefined) return [...scene(board).map(objectOf), ...Array.from(board.edges.values(), connector)]
  const found = at(board, place)
  return found === undefined ? [] : [found]
}
function content(board: BoardReader, item: Item) {
  if ('edge' in item) return [item.text, item.edge]
  const frame = board.frames.get(item.id)
  return [
    item.text,
    item.frame,
    ...(frame?.artwork === undefined ? [] : [printOfContent(frame.artwork)]),
    ...(frame?.calendar === undefined ? [] : [printOfContent(frame.calendar)]),
    ...(frame?.branches === undefined ? [] : [printOfContent(frame.branches)]),
  ]
}
function inspect(board: BoardReader, item: Item) {
  if ('edge' in item) {
    const edge = connectorAt(board, item.id)
    if (!edge) return item
    const path = routeEach([edge], scene(board))[0]?.path
    if (!path) return item
    const detail = isRefusal(path)
      ? { unavailable: path.message }
      : { route: { points: path.points.map(({ x, y }) => ({ x, y })), label: { x: path.label.x, y: path.label.y } } }
    return { ...item, edge: { ...item.edge, ...detail } }
  }
  const calendar = board.frames.get(item.id)?.calendar
  const linked = item.frame.binding !== undefined || calendar !== undefined
  const chain = linked ? ancestry(board, item.id) : []
  const linkState =
    isRefusal(chain) || chain.some((entry) => entry.hidden)
      ? 'hidden'
      : board.template !== undefined || chain.some((entry) => entry.locked)
        ? 'locked'
        : 'visible'
  const current = !linked ? item.frame : { ...item.frame, linkState, ...(calendar === undefined ? {} : { calendar }) }
  const art = board.frames.get(item.id)?.artwork
  const tree = item.frame.mindMap
  const frame =
    tree === undefined
      ? current
      : {
          ...current,
          mindMap: { ...tree, nodes: mapNodes({ ...item.frame, branches: board.frames.get(item.id)?.branches }) },
        }
  if (!frame.ink || art?.kind !== 'ink') return { ...item, frame }
  return {
    ...item,
    frame: {
      ...frame,
      ink: { ...frame.ink, samples: art.samples.map(({ x, y, pressure }) => ({ x, y, pressure })) },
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
  return new Map<string, Item>(objects(board).map((item) => [item.id, item]))
}
function inView(board: BoardReader, view: Viewport): Item[] | Refusal {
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
  const items: Item[] = frames
    .filter(
      (frame) => visible.has(frame.id) || (frame.branches !== undefined && mapDiagram(frame, view.region).length > 0),
    )
    .map(objectOf)
  const { left, right, top, bottom } = view.region
  for (const { edge, path } of routeEach(board.edges.values(), frames)) {
    if (isRefusal(path)) continue
    if (
      path.points.some((p, i) => {
        const q = path.points[i + 1]
        return (
          q !== undefined &&
          Math.min(p.x, q.x) <= right &&
          Math.max(p.x, q.x) >= left &&
          Math.min(p.y, q.y) <= bottom &&
          Math.max(p.y, q.y) >= top
        )
      })
    )
      items.push(connector(edge))
  }
  return items
}

function viewportNote(): string {
  const example = viewport({ center: { x: 0, y: 0 }, width: 800, height: 600, zoom: 1 })
  if (isRefusal(example)) throw new Error(example.message)
  return (
    'Viewers can fetch a private Board region. Use a world center, width and height in pixels and zoom in pixels per world unit. Add the file ID to ' +
    JSON.stringify(example.request)
  )
}

function read(board: BoardReader, ask: ReadAsk, layout: boolean, pages: boolean): ReadPart | Refusal {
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
    return refuse('deleted', 'Choose a frame or connector ID from the outline')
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
        ...(pages && atLeast(ask.role, 'editor')
          ? [
              'Use board.importPages through create with type board and from set to your first PDF or PPTX upload. Supply boardPages.pages with page, mode, x, y, scale and optional additional file upload IDs. Choose editable text or a locked backdrop.',
            ]
          : []),
        ...(board.template === undefined && atLeast(ask.role, 'editor')
          ? [
              'Use session with board.brainstorm, step start, this revision and scope board. Keep notes private with step set. Use edit with boardReveal only when ready to share with everyone who can read the Board.',
              'Use session with board.breakout, step inspect to find rooms or start to assign frames to existing editors. Join with the room ID, session, sequence and revision. Rename one assigned frame via edit with boardRoom and exactRevision true. Leave to return to this Board.',
            ]
          : []),
        ...(board.template === undefined ? [] : ['board.template:' + JSON.stringify(board.template)]),
      ],
      outline: page.map((item) => ({
        id: item.id,
        place: item.place,
        title: item.text,
        ...('frame' in item && item.frame.parent !== null ? { parent: item.frame.parent } : {}),
      })),
    }
  if (ask.what === 'object')
    return {
      ...more,
      objects: ask.place !== undefined && view === undefined ? page.map((item) => inspect(board, item)) : page,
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
  if (connectorAt(board, key)) return placeFrom(key)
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
  const pages = layout && allow !== undefined && boardPageEdits.every(allow)
  return serve({
    ...(pages ? { importPages } : {}),
    name: 'board',
    core,
    common: core.edits.map((edit) => edit.name),
    read: (board, ask) => read(board, ask, layout, pages),
    ...(layout ? { exportSelection: powerPoint } : {}),
    differences,
    placeOf: address,
    shownAt: (board, place) => address(board, root(place)),
    marks: (board) => (place) => {
      const current = at(board, root(place))
      return current === undefined ? undefined : printOfContent(content(board, current))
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
      ...Array.from(board.edges.values(), ({ id, label }) => ({
        place: id,
        shownAt: id,
        title: '',
        text: label,
        role: 'viewer' as const,
      })),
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
