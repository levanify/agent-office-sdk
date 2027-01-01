import * as Result from 'effect/Result'
import * as Schema from 'effect/Schema'
import { oneBy } from './one-by.ts'
import { readAs } from './read-as.ts'
import { giving, word } from './action.ts'
import { localCell } from './sheet-address.ts'

const operand = Schema.Union([
  Schema.Finite,
  Schema.Boolean,
  Schema.Null,
  giving({
    error: word([
      '#NULL!',
      '#DIV/0!',
      '#VALUE!',
      '#REF!',
      '#NAME?',
      '#NUM!',
      '#N/A',
      '#GETTING_DATA',
      '#SPILL!',
      '#CALC!',
      '#FIELD!',
      '#BLOCKED!',
      '#UNKNOWN!',
      '#BUSY!',
      '#CONNECT!',
    ]),
  }),
])
const at = Schema.String.check(
  Schema.isMinLength(4),
  Schema.isMaxLength(80),
  Schema.makeFilter((place) => {
    const split = place.lastIndexOf('!')
    return split > 0 && Result.isSuccess(readAs(localCell, place.slice(split + 1)))
  }),
)
const step = Schema.Union([
  giving({ operation: Schema.Literal('read'), at, result: operand }),
  giving({ operation: Schema.Literal('value'), result: operand }),
  giving({ operation: word(['positive', 'negate', 'percent']), input: operand, result: operand }),
  giving({
    operation: word(['+', '-', '*', '/', '^', '=', '<>', '<', '<=', '>', '>=']),
    left: operand,
    right: operand,
    result: operand,
  }),
])
export const evaluation = Schema.optional(
  oneBy('state', [
    giving({
      state: Schema.Literal('complete'),
      steps: Schema.Array(step).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
    }),
    giving({
      state: Schema.Literal('unavailable'),
      reason: word(['limit', 'restricted', 'not_current', 'unsupported', 'cycle']),
    }).check(
      Schema.makeFilter((shown) => shown['steps'] === undefined, {
        message: 'Steps come only with a complete explanation',
      }),
    ),
  ]),
).annotate({
  description:
    'Inspect one cell to see direct inputs and arithmetic in calculation order, or the reason no explanation is available. Maximum 256 tokens and 64 steps.',
})
