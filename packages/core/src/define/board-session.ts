import { roomCommand, roomScreen } from './board-room.ts'
import { z } from 'zod'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'
const action = z.literal('board.brainstorm')
const scope = z.literal('board').describe('On reveal, share every note with everyone who can read this Board.')
const revealAt = z.iso
  .datetime()
  .describe('An earliest reveal time in UTC. Publishing still requires explicit confirmation.')
const sequence = z.int().positive()
const update = { action, session: id, sequence, revision: version }
const note = taking({
  edit: z.literal('addFrame'),
  label: z.string().min(1).max(2048).regex(/\S/),
  x: z.number(),
  y: z.number(),
  width: z.number().positive(),
  height: z.number().positive(),
  clip: z.boolean(),
})
export const privateNotes = z.array(note).max(32)
export const boardReveal = taking({ session: id, sequence, scope })
const brainstormCommand = z.discriminatedUnion('step', [
  taking({
    action,
    step: z
      .literal('start')
      .describe(
        'Resume your pending batch on this sign-in or start a new batch. A prior earliest reveal time stays in force.',
      ),
    revision: version,
    scope,
    revealAt: revealAt.optional(),
  }),
  taking({ action, step: z.literal('inspect'), session: id }),
  taking({ ...update, step: z.literal('set'), edits: privateNotes }),
  taking({ ...update, step: z.enum(['undo', 'redo', 'close']) }),
])
export const boardScreen = giving({
  action,
  revision: version,
  scope,
  revealAt: revealAt.optional(),
  edits: privateNotes,
  canUndo: z.boolean(),
  canRedo: z.boolean(),
})
export const boardCommand = z.union([brainstormCommand, roomCommand])
export const boardView = z.union([boardScreen, roomScreen])
