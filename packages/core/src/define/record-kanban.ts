import { z } from 'zod'
import { taking, giving } from './action.ts'
import { id } from './fields.ts'

const move = taking({
  record: id,
  destination: id.nullable().describe('Single choice option ID. Use null for an unassigned card.'),
  position: z.int().nonnegative().describe('Zero-based insertion index after removing the moving card.'),
})
export const recordKanban = taking({ group: id, rank: id, move: move.optional() })
export type CardMove = Readonly<z.infer<typeof move>>
const lane = giving({ id: id.nullable(), label: z.string(), count: z.int().nonnegative(), ids: z.array(id).readonly() })
const change = giving({ edit: z.literal('setField'), table: id, field: id, record: id, display: z.string().nullable() })
export const cardEdits = z.array(change).max(1_000).readonly()
export type CardEdits = z.infer<typeof cardEdits>
export const recordBoard = giving({ lanes: z.array(lane).readonly(), edits: cardEdits.optional() })
export type RecordBoard = Readonly<z.infer<typeof recordBoard>>
