import * as Schema from 'effect/Schema'
import { oneBy } from './one-by.ts'
import { taking, giving } from './action.ts'
import { id, version } from './fields.ts'

const point = taking({ x: Schema.Finite, y: Schema.Finite })
const location = taking({
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  zoom: Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(16)),
})
const view = Schema.Union([location, taking({ ...location.fields, position: point, anchor: point })])
const action = Schema.Literal('pdf.navigate')
const update = { action, session: id, sequence: Schema.Int.check(Schema.isGreaterThan(0)) }
export const pdfCommand = oneBy('step', [
  taking({ action, step: Schema.Literal('start'), revision: version, view }),
  taking({ action, step: Schema.Literals(['inspect', 'poll', 'resume']), session: id }),
  taking({ ...update, step: Schema.Literal('set'), view }),
  taking({ ...update, step: Schema.Literals(['back', 'forward', 'close']) }),
])
export const pdfScreen = giving({
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  zoom: Schema.Finite.check(Schema.isGreaterThan(0)),
  canBack: Schema.Boolean,
  canForward: Schema.Boolean,
  frame: giving({
    x: Schema.Finite,
    y: Schema.Finite,
    width: Schema.Finite.check(Schema.isGreaterThan(0)),
    height: Schema.Finite.check(Schema.isGreaterThan(0)),
  }),
  matrix: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(6, 6)),
  inverse: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(6, 6)),
})
