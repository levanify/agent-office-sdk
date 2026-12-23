import { z } from 'zod'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'

const action = z.literal('document.collapse')
const update = { action, session: id, sequence: z.int().positive(), revision: version }
const heading = z.string().regex(/^k_[0-9A-Za-z]+$/)
const steps = z.discriminatedUnion('step', [
  taking({ action, step: z.literal('start'), revision: version }),
  taking({ action, step: z.literal('inspect'), session: id }),
  taking({ ...update, step: z.literal('set'), headingId: heading, expanded: z.boolean() }),
  taking({ ...update, step: z.enum(['undo', 'redo', 'close']) }),
])
export const foldCommand = taking({
  action,
  step: z
    .enum(['start', 'inspect', 'set', 'undo', 'redo', 'close'])
    .describe(
      'start needs revision. inspect needs session. set needs session, sequence, revision, headingId and expanded. undo, redo and close need session, sequence and revision',
    ),
  session: id.optional(),
  sequence: update.sequence.optional(),
  revision: version.optional(),
  headingId: heading.optional(),
  expanded: z.boolean().optional(),
}).pipe(steps)
export const foldScreen = giving({
  revision: version,
  visible: z.array(heading).readonly(),
  folded: z.array(heading).readonly(),
  canUndo: z.boolean(),
  canRedo: z.boolean(),
})
