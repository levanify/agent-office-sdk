import * as Schema from 'effect/Schema'
import { listOf } from './ids.ts'
import { oneBy } from './one-by.ts'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'

const action = Schema.Literal('document.collapse')
const update = { action, session: id, sequence: Schema.Int.check(Schema.isGreaterThan(0)), revision: version }
const heading = Schema.String.check(Schema.isPattern(/^k_[0-9A-Za-z]+$/))
const steps = oneBy('step', [
  taking({ action, step: Schema.Literal('start'), revision: version }),
  taking({ action, step: Schema.Literal('inspect'), session: id }),
  taking({ ...update, step: Schema.Literal('set'), headingId: heading, expanded: Schema.Boolean }),
  taking({ ...update, step: Schema.Literals(['undo', 'redo', 'close']) }),
])
export const foldCommand = taking({
  action,
  step: Schema.Literals(['start', 'inspect', 'set', 'undo', 'redo', 'close']).annotate({
    description:
      'start needs revision. inspect needs session. set needs session, sequence, revision, headingId and expanded. undo, redo and close need session, sequence and revision',
  }),
  session: Schema.optional(id),
  sequence: Schema.optional(update.sequence),
  revision: Schema.optional(version),
  headingId: Schema.optional(heading),
  expanded: Schema.optional(Schema.Boolean),
}).pipe(Schema.decodeTo(steps))
export const foldScreen = giving({
  revision: version,
  visible: listOf(heading),
  folded: listOf(heading),
  canUndo: Schema.Boolean,
  canRedo: Schema.Boolean,
})
