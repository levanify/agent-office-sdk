import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
export const iteration = Schema.optional(
  giving({
    state: word(['converged', 'limit']),
    rounds: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(32767)),
    residual: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0))),
  }),
).annotate({
  description:
    'Observed circular calculation, actual rounds and largest final absolute change when finite. Limit means the stopping threshold was not satisfied.',
})
