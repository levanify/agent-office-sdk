export { viewport, type Viewport, type WorldPoint, type PixelPoint, type Region } from './model/viewport.ts'
export { spatialIndex, type SpatialIndex, type Bounds } from './model/spatial-index.ts'
import { defineType, isRefusal, LocalSession, type EditCommand, type SessionHost } from '@office/core'
import type { Board, BoardReader } from './model/frame.ts'
import { readBoard, saveBoard } from './file/snapshot.ts'
import { connectFrames } from './edits/connectors/connect-frames.ts'
import { reconnectFrames } from './edits/connectors/reconnect-frames.ts'
import { restoreConnector } from './edits/undo/restore-connector.ts'
import { addFrame } from './edits/frames/add-frame.ts'
import { lockFrame } from './edits/frames/lock-frame.ts'
import { moveFrame } from './edits/frames/move-frame.ts'
import { renameFrame } from './edits/frames/rename-frame.ts'
import { reparentFrame } from './edits/frames/reparent-frame.ts'
import { restoreFrame } from './edits/undo/restore-frame.ts'

export { scene, type BoardReader, type Frame } from './model/frame.ts'
const edits = Object.freeze([addFrame, connectFrames, reconnectFrames, lockFrame, moveFrame, renameFrame, reparentFrame])
export type BoardEdit = EditCommand<typeof edits[number]>
export const board = defineType<BoardReader, Board>()({
  name: 'board', edits, inverses: [restoreFrame, restoreConnector],
  empty: title => saveBoard({ title, frames: new Map(), children: new Map(), edges: new Map() }),
  open: bytes => {
    const result = readBoard(bytes)
    if (isRefusal(result)) throw new Error(result.message)
    return result
  },
  save: saveBoard,
  overlaps: (_state, a, b) => typeof a === 'string' && (a === b || a.startsWith(b + '/') || b.startsWith(a + '/')),
  settle: () => undefined, putResults: () => undefined,
})

export const boards = Object.freeze({
  create: (title: string, host: SessionHost) => new LocalSession<BoardReader, Board, BoardEdit>(board, board.empty(title), host),
  open: (bytes: Uint8Array, host: SessionHost) => {
    const parsed = readBoard(bytes)
    return isRefusal(parsed) ? parsed : new LocalSession<BoardReader, Board, BoardEdit>(board, bytes, host)
  },
})
export { interact } from './layout/interaction.ts'
export { routes } from './layout/routes.ts'
