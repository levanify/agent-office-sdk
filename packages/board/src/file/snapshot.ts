import { refuse, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { z } from 'zod'
import { frame, type Board, type BoardReader, type FrameId } from '../model/frame.ts'

const snapshot = z.strictObject({ version: z.literal(1), title: z.string(), frames: z.array(frame) })
export function saveBoard(state: BoardReader): Uint8Array {
  return bytesOfText(JSON.stringify({ version: 1, title: state.title, frames: Array.from(state.frames.values()) }))
}

export function readBoard(bytes: Uint8Array): Board | Refusal {
  const invalid = () => refuse('invalid', 'Supply a version 1 board with unique frames and an acyclic parent tree')
  let raw: unknown
  try { raw = JSON.parse(textOfBytes(bytes)) } catch { return invalid() }
  const parsed = snapshot.safeParse(raw)
  if (!parsed.success) return invalid()
  const frames = new Map(parsed.data.frames.map(item => [item.id, item]))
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
  return { title: parsed.data.title, frames }
}
