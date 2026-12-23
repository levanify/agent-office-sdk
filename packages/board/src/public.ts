import { raster, pdf } from './layout/output.ts'
export type { RasterSpec, RasterTile } from './layout/output.ts'
import { arrangeFrames } from './edits/frames/arrange-frames.ts'
import { sheet } from './read/sheet.ts'
import { bindSheet } from './edits/frames/bind-sheet.ts'
export type { SheetRange } from './read/sheet.ts'
export type { SheetLink } from './model/binding.ts'
import { schedule } from './read/calendar.ts'
import { setCalendar } from './edits/frames/set-calendar.ts'
export type { CalendarSource } from './read/calendar.ts'
export type { CalendarInput } from './model/calendar.ts'
import { mindMap } from './layout/mind-map.ts'
import { addBranch } from './edits/frames/add-branch.ts'
import { moveBranch } from './edits/frames/move-branch.ts'
import { discussions } from './read/discussions.ts'
import { deleteComment, editComment, putMarginBack, replyToComment, resolveComment } from '@office/draw'
import { addComment } from './edits/margin/add-comment.ts'
import { history } from './file/history.ts'
import { offline, resume, type BoardAccess } from './file/offline.ts'
import { media } from './layout/media.ts'
import { setInkPoint } from './edits/frames/set-ink-point.ts'
import { drawStroke } from './edits/frames/draw-stroke.ts'
import { resizePicture } from './edits/frames/resize-picture.ts'
import { insertPicture } from './edits/frames/insert-picture.ts'
import { chart, range } from './layout/matrix.ts'
import { plotBoardTable } from './edits/frames/plot-board-table.ts'
import { resizeBoardRow } from './edits/frames/resize-board-row.ts'
import { setBoardCell } from './edits/frames/set-board-cell.ts'
import { setBoardTable } from './edits/frames/set-board-table.ts'
import { embedded } from './read/embedded.ts'
export type { RecordSource } from './read/embedded.ts'
import { bindRecords } from './edits/frames/bind-records.ts'
import { insertDiagram } from './edits/frames/insert-diagram.ts'
import { importDiagram } from './edits/frames/import-diagram.ts'
import { importFlow } from './edits/frames/import-flow.ts'
import { restoreFlow } from './edits/undo/restore-flow.ts'
import { resizeLane } from './edits/frames/resize-lane.ts'
import { styleFrame } from './edits/frames/style-frame.ts'
export { vector } from './layout/vector.ts'
import { hideFrame } from './edits/frames/hide-frame.ts'
export { present } from './layout/presentation.ts'
export { vote, timer } from './model/facilitation.ts'
import { copyBoard, templateLibrary } from './file/templates.ts'
import { stackFrame } from './edits/frames/stack-frame.ts'
export { viewport, viewportAt, type Viewport, type WorldPoint, type PixelPoint, type Region } from './model/viewport.ts'
export { spatialIndex, type SpatialIndex, type Bounds } from './model/spatial-index.ts'
import { defineType, isRefusal, refuse, LocalSession, type EditCommand, type SessionHost } from '@office/core'
import { Board, type BoardReader } from './model/frame.ts'
import { readBoard, saveBoard } from './file/snapshot.ts'
import { connectFrames } from './edits/connectors/connect-frames.ts'
import { reconnectFrames } from './edits/connectors/reconnect-frames.ts'
import { restoreConnector } from './edits/undo/restore-connector.ts'
import { addFrame, ordinaryFrame } from './edits/frames/add-frame.ts'
import { lockFrame } from './edits/frames/lock-frame.ts'
import { moveFrame } from './edits/frames/move-frame.ts'
import { renameFrame } from './edits/frames/rename-frame.ts'
import { reparentFrame } from './edits/frames/reparent-frame.ts'
import { restoreFrame } from './edits/undo/restore-frame.ts'

export { copyBoard }
export { ancestry, frameInWorld, scene, type BoardReader, type Frame } from './model/frame.ts'
const edits = Object.freeze([
  arrangeFrames,
  bindSheet,
  setCalendar,
  addBranch,
  moveBranch,
  addComment,
  replyToComment,
  editComment,
  resolveComment,
  deleteComment,
  addFrame,
  bindRecords,
  setInkPoint,
  drawStroke,
  resizePicture,
  insertPicture,
  plotBoardTable,
  resizeBoardRow,
  setBoardCell,
  setBoardTable,
  insertDiagram,
  importDiagram,
  importFlow,
  resizeLane,
  styleFrame,
  hideFrame,
  stackFrame,
  connectFrames,
  reconnectFrames,
  lockFrame,
  moveFrame,
  renameFrame,
  reparentFrame,
])
export type BoardEdit = EditCommand<(typeof edits)[number]>
export const board = defineType<BoardReader, Board>()({
  name: 'board',
  edits,
  inverses: [putMarginBack, restoreFrame, restoreConnector, restoreFlow],
  empty: (title) => saveBoard(new Board(title, [])),
  open: (bytes) => {
    const result = readBoard(bytes)
    if (isRefusal(result)) throw new Error(result.message)
    return result
  },
  save: saveBoard,
  overlaps: (_state, a, b) => typeof a === 'string' && (a === b || a.startsWith(b + '/') || b.startsWith(a + '/')),
  settle: () => undefined,
  putResults: () => undefined,
})

function duplicate(bytes: Uint8Array, title: string, host: SessionHost) {
  const ids = host.context().ids
  const copy = copyBoard(bytes, title, () => ids.next())
  return isRefusal(copy) ? copy : new LocalSession<BoardReader, Board, BoardEdit>(board, copy, host)
}

export const boards = Object.freeze({
  raster,
  pdf,
  history,
  discussions,
  mindMap,
  schedule,
  sheet,
  offline: (bytes: Uint8Array, revision: number, host: SessionHost, grant: BoardAccess) =>
    offline<BoardEdit>(board, bytes, revision, host, grant),
  resume: (bytes: Uint8Array, host: SessionHost, grant: BoardAccess) => resume<BoardEdit>(board, bytes, host, grant),
  media,
  range,
  chart,
  embedded,
  duplicate,
  library: () => templateLibrary(duplicate),
  create: (title: string, host: SessionHost) =>
    new LocalSession<BoardReader, Board, BoardEdit>(board, board.empty(title), host),
  open: (bytes: Uint8Array, host: SessionHost) => {
    const parsed = readBoard(bytes)
    if (isRefusal(parsed)) return parsed
    const access =
      parsed.template === undefined
        ? host
        : {
            context: () => host.context(),
            guard: { allow: () => refuse('locked', 'Make an editable copy of this template first') },
          }
    return new LocalSession<BoardReader, Board, BoardEdit>(board, bytes, access)
  },
})
export { faceBounds } from './model/face.ts'
export { boardPowerPoint, slideSelection, clippedFace } from './layout/powerpoint.ts'
export { plain as plainFrame } from './layout/pages.ts'
export { interact } from './layout/interaction.ts'
export type { Connector } from './model/connector.ts'
export { mapNodes, mapDiagram } from './layout/mind-map.ts'
export { routes, routeEach, connectorAt } from './layout/routes.ts'

function openFrames(
  bytes: Uint8Array,
  {
    styled = false,
    visibility = false,
    pictures = false,
    ink = false,
    connectors = false,
    maps = false,
    models = false,
    records = false,
    schedules = false,
  } = {},
) {
  const state = board.open(bytes)
  if ((!connectors && state.edges.size > 0) || state.margin.comments.length > 0)
    throw new Error('A frame-only board cannot contain connectors or discussions')
  for (const edge of state.edges.values())
    if (!models && edge.semantic !== undefined) throw Error('Choose a Board engine that accepts diagram semantics')
  for (const {
    style,
    noteOwner,
    hidden,
    artwork,
    branches,
    entity,
    binding,
    calendar,
    ...item
  } of state.frames.values()) {
    if ((artwork?.kind === 'picture' && !pictures) || (artwork?.kind === 'ink' && !ink))
      throw Error('Choose a Board engine that accepts this media')
    if (
      (!styled && (style !== undefined || noteOwner !== undefined)) ||
      (!visibility && hidden !== undefined) ||
      (!models && entity !== undefined) ||
      (!records && binding !== undefined) ||
      (!schedules && calendar !== undefined) ||
      (!maps && branches !== undefined) ||
      !ordinaryFrame(item)
    )
      throw new Error('A frame-only board cannot contain extended objects')
  }
  return state
}
export const basicFrameEngine = defineType<BoardReader, Board>()({
  ...board,
  edits: [addFrame, lockFrame, moveFrame, renameFrame, reparentFrame],
  inverses: [restoreFrame],
  open: (bytes) => openFrames(bytes),
})
const layoutEdits = Object.freeze([resizeLane, arrangeFrames, styleFrame])
const presentationEdits = Object.freeze([...layoutEdits, stackFrame, hideFrame])
export const frameEngine = defineType<BoardReader, Board>()({
  ...basicFrameEngine,
  edits: [...basicFrameEngine.edits, ...layoutEdits],
  open: (bytes) => openFrames(bytes, { styled: true }),
})
export const presentationFrameEngine = defineType<BoardReader, Board>()({
  ...basicFrameEngine,
  edits: [...basicFrameEngine.edits, ...presentationEdits],
  open: (bytes) => openFrames(bytes, { styled: true, visibility: true }),
})
export function frameEngineFor(allow: (name: string) => boolean) {
  const layout = [
    ...presentationEdits,
    bindRecords,
    setCalendar,
    importFlow,
    importDiagram,
    insertDiagram,
    insertPicture,
    resizePicture,
    drawStroke,
    setInkPoint,
    connectFrames,
    reconnectFrames,
    addBranch,
    moveBranch,
  ].filter((edit) => allow(edit.name))
  const models = layout.includes(importDiagram) || layout.includes(insertDiagram),
    graph = models || layout.includes(importFlow)
  const connectors = layout.includes(connectFrames) || layout.includes(reconnectFrames)
  return defineType<BoardReader, Board>()({
    ...basicFrameEngine,
    edits: [...basicFrameEngine.edits, ...layout],
    inverses: [restoreFrame, ...(connectors ? [restoreConnector] : []), ...(graph ? [restoreFlow] : [])],
    open: (bytes) =>
      openFrames(bytes, {
        styled: layout.includes(styleFrame) || layout.includes(importFlow),
        models,
        records: layout.includes(bindRecords),
        schedules: layout.includes(setCalendar),
        maps: layout.includes(addBranch) || layout.includes(moveBranch),
        visibility: layout.includes(hideFrame),
        pictures: layout.includes(insertPicture) || layout.includes(resizePicture),
        ink: layout.includes(drawStroke) || layout.includes(setInkPoint),
        connectors: connectors || graph,
      }),
  })
}
