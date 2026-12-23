import { z } from 'zod'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'
import { filterView, shownFilter } from './sheet-requests.ts'

const action = z.literal('spreadsheet.filterView')
const update = { action, session: id, sequence: z.int().positive(), revision: version }
const place = z.string().trim().min(1).max(500)
const target = place.describe('A worksheet range with headers or a table')
const steps = z.discriminatedUnion('step', [
  taking({ action, step: z.literal('inspect') }),
  taking({
    ...update,
    step: z.literal('save'),
    place: target,
    view: filterView,
    replace: z.literal(true).optional(),
  }),
  taking({ ...update, step: z.literal('remove'), name: filterView.shape.name }),
  taking({ ...update, step: z.enum(['undo', 'redo']) }),
])
export const filterCommand = taking({
  action,
  step: z
    .enum(['inspect', 'save', 'remove', 'undo', 'redo'])
    .describe(
      'inspect needs nothing else. save needs session, sequence, revision, place and view, and replace to overwrite a name. remove needs session, sequence, revision and name. undo and redo need session, sequence and revision',
    ),
  session: id.optional(),
  sequence: update.sequence.optional(),
  revision: version.optional(),
  place: target.optional(),
  view: filterView.optional(),
  replace: z.literal(true).optional(),
  name: filterView.shape.name.optional(),
}).pipe(steps)
export const filterScreen = giving({
  action,
  revision: version,
  views: z
    .array(giving({ place: place.optional().describe('Current address if accessible'), view: shownFilter }))
    .max(24),
  canUndo: z.boolean(),
  canRedo: z.boolean(),
})
