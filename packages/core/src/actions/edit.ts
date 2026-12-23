import { boardRoom } from '../define/board-room.ts'
import { boardReveal } from '../define/board-session.ts'
import { boardUpdate } from '../define/board-at.ts'
import { z } from 'zod'
import { forms, giving, taking, writes } from '../define/action.ts'
import {
  answer,
  based,
  callId,
  editBatch,
  id,
  next,
  status,
  taken,
  told,
  toldFields,
  version,
} from '../define/fields.ts'

export const edit = writes({
  role: 'commenter',
  does: 'Apply edits together, or none of them',
  input: taking({
    boardRoom: boardRoom
      .optional()
      .describe(
        'While in a board.breakout room, send the main Board id, session and current sequence. Rename one assigned frame with exactRevision true on the room Board.',
      ),
    boardReveal: boardReveal
      .optional()
      .describe(
        'Reveal your private board.brainstorm batch to all readers. Submit its exact edits with exactRevision true and no draft.',
      ),
    boardAt: boardUpdate
      .optional()
      .describe(
        'Send the same Board id, frame and revision with the move or Gantt schedule containing the resize planned on this table. Include every returned setField edit and exactRevision true.',
      ),
    id,
    draft: z.string().max(200).optional().describe('"new" starts a private copy, and its ID goes on with it'),
    baseRevision: version,
    exactRevision: z
      .boolean()
      .optional()
      .describe(
        'Require baseRevision to match the current main file at save, even for unrelated changes. Not available for folders, file renames or drafts.',
      ),
    reliedOn: z
      .array(z.string().max(500))
      .min(1)
      .max(1_000)
      .optional()
      .describe(
        'Leave it out, and the edit relies on everything you were shown. Or name the "seen" of single replies, if it depends only on what those showed',
      ),
    edits: editBatch,
    changeId: callId,
    ...based,
  }),
  reply: giving({
    status,
    approvalUrl: z.string().optional(),
    ...taken,
    revision: z.int().optional(),
    draft: id.optional(),
    alsoChanged: z
      .array(giving({ id, place: z.string() }))
      .optional()
      .describe(
        'What somebody else changed since you read it for this request. The edit was made all the same, as "reliedOn" left it out',
      ),
    made: z.array(giving({ as: z.string(), id: z.string(), place: z.string() })).optional(),
    ...told,
    next,
    ...answer,
  }).meta(
    forms('status', { done: ['change', 'revision'], waiting_for_approval: ['approvalUrl'] }, [
      'draft?',
      'alsoChanged?',
      'made?',
      'next?',
      ...toldFields,
    ]),
  ),
})
