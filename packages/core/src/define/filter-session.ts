import * as Schema from 'effect/Schema'
import { oneBy } from './one-by.ts'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'
import { filterView, shownFilter } from './sheet-requests.ts'

const action = Schema.Literal('spreadsheet.filterView')
const update = { action, session: id, sequence: Schema.Int.check(Schema.isGreaterThan(0)), revision: version }
const place = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(500))
const target = place.annotate({ description: 'A worksheet range with headers or a table' })
const steps = oneBy('step', [
  taking({ action, step: Schema.Literal('inspect') }),
  taking({
    ...update,
    step: Schema.Literal('save'),
    place: target,
    view: filterView,
    replace: Schema.optional(Schema.Literal(true)),
  }),
  taking({ ...update, step: Schema.Literal('remove'), name: filterView.fields.name }),
  taking({ ...update, step: Schema.Literals(['undo', 'redo']) }),
])
export const filterCommand = taking({
  action,
  step: Schema.Literals(['inspect', 'save', 'remove', 'undo', 'redo']).annotate({
    description:
      'inspect needs nothing else. save needs session, sequence, revision, place and view, and replace to overwrite a name. remove needs session, sequence, revision and name. undo and redo need session, sequence and revision',
  }),
  session: Schema.optional(id),
  sequence: Schema.optional(update.sequence),
  revision: Schema.optional(version),
  place: Schema.optional(target),
  view: Schema.optional(filterView),
  replace: Schema.optional(Schema.Literal(true)),
  name: Schema.optional(filterView.fields.name),
}).pipe(Schema.decodeTo(steps))
export const filterScreen = giving({
  action,
  revision: version,
  views: Schema.Array(
    giving({
      place: Schema.optional(place).annotate({ description: 'Current address if accessible' }),
      view: shownFilter,
    }),
  ).check(Schema.isMaxLength(24)),
  canUndo: Schema.Boolean,
  canRedo: Schema.Boolean,
})
