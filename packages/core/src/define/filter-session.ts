import { z } from 'zod'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'
import { filterView } from './sheet-requests.ts'

const action = z.literal('spreadsheet.filterView')
const update = { action, session: id, sequence: z.int().positive(), revision: version }
const place = z.string().trim().min(1).max(500)
export const filterCommand = z.discriminatedUnion('step', [
  taking({ action, step: z.literal('inspect') }),
  taking({
    ...update,
    step: z.literal('save'),
    place: place.describe('A worksheet range with headers or a table'),
    view: filterView,
    replace: z.literal(true).optional(),
  }),
  taking({ ...update, step: z.literal('remove'), name: filterView.shape.name }),
  taking({ ...update, step: z.enum(['undo', 'redo']) }),
])
export const filterScreen = giving({
  action,
  revision: version,
  views: z
    .array(giving({ place: place.optional().describe('Current address if accessible'), view: filterView }))
    .max(24),
  canUndo: z.boolean(),
  canRedo: z.boolean(),
})
