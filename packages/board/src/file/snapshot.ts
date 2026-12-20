import { refuse, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { z } from 'zod'
import { frame, Board, snapshotBounds, type BoardReader, type FrameId } from '../model/frame.ts'

const snapshot = z.strictObject({ version: z.literal(1), title: z.string(), frames: z.array(frame) })
export function saveBoard(state: BoardReader): Uint8Array {
  return bytesOfText(JSON.stringify({ version: 1, title: state.title, frames: Array.from(state.frames.values()) }))
}

export function readBoard(bytes: Uint8Array): Board | Refusal {
  const invalid = () => refuse('invalid', 'Supply a version 1 board with unique frames and an acyclic parent tree')
  let parsed
  try { parsed = snapshot.safeParse(JSON.parse(textOfBytes(bytes))) } catch { return invalid() }
  if (!parsed.success) return invalid()
  const state = new Board(parsed.data.title, parsed.data.frames)
  const frames = state.frames
  if (frames.size !== parsed.data.frames.length) return invalid()
  const done = new Set<FrameId>()
  for (const id of frames.keys()) {
    const path = new Set<FrameId>()
    let cursor: FrameId | null = id
    while (cursor !== null && !done.has(cursor)) {
      if (path.has(cursor)) return invalid()
      const item = frames.get(cursor)
      if (item === undefined) return invalid()
      path.add(cursor)
      cursor = item.parent
    }
    for (const key of path) done.add(key)
  }
  return snapshotBounds(state) ? state : invalid()
}
