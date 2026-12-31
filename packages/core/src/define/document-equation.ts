import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
export const equations = Schema.Array(
  giving({
    index: Schema.Int.check(Schema.isGreaterThan(0)),
    offset: Schema.Natural,
    expression: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2000)),
    mathStyle: word(['inline', 'display']),
  }),
)
