import { z } from 'zod'
import { giving, taking } from './action.ts'
import { id, version } from './fields.ts'

const action = z.literal('board.breakout')
const session = { action, session: id, sequence: z.int().positive() }
const assignment = taking({
  id: id.describe('A separate Board that you own. Room access never grants access to a file.'),
  revision: version,
  frames: z.array(id).min(1).max(64).describe('Visible root frames to work on in this room'),
  members: z
    .array(z.string().trim().min(1).max(320))
    .min(1)
    .max(64)
    .describe('IDs or email addresses of existing editors of both Boards'),
})
export const roomCommand = z.discriminatedUnion('step', [
  taking({ action, step: z.literal('start'), revision: version, groups: z.array(assignment).min(1).max(12) }),
  taking({ action, step: z.literal('inspect') }),
  taking({ ...session, step: z.literal('join'), revision: version, room: id, mainFrame: id.optional() }),
  taking({ ...session, step: z.enum(['leave', 'close']) }),
])
export const boardRoom = taking({ id, session: id, sequence: session.sequence })
export const roomScreen = giving({
  action,
  revision: version,
  host: z.boolean(),
  groups: z.array(giving({ id, title: z.string() })),
  mainFrame: id.optional(),
  current: giving({
    id,
    revision: version,
    frames: z.array(giving({ id, label: z.string(), locked: z.boolean() })),
  }).optional(),
})
