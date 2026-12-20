import { refuse, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { z } from 'zod'
import { frame, Board, validTree, type BoardReader } from '../model/frame.ts'

const snapshot = z.strictObject({ version: z.literal(1), title: z.string(), frames: z.array(frame) })
export function saveBoard(state: Pick<BoardReader, 'title' | 'frames'>): Uint8Array {
  return bytesOfText(JSON.stringify({ version: 1, title: state.title, frames: Array.from(state.frames.values()) }))
}

export function readBoard(bytes: Uint8Array): Board | Refusal {
  const invalid = () => refuse('invalid', 'Supply a version 1 board with unique frames and an acyclic parent tree')
  let parsed
  try { parsed = snapshot.safeParse(JSON.parse(textOfBytes(bytes))) } catch { return invalid() }
  if (!parsed.success) return invalid()
  const state = new Board(parsed.data.title, parsed.data.frames)
  return state.frames.size === parsed.data.frames.length && validTree(state) ? state : invalid()
}
