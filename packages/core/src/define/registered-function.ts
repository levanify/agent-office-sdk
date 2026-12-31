import { Schema } from 'effect'
import { taking } from './action.ts'
import { giving, word } from './action.ts'
const limits = { characters: 512, tokens: 128, parameters: 8 } as const
const identifier = Schema.String.check(Schema.isPattern(/^[A-Za-z][A-Za-z0-9]{0,23}$/))
const scalars = ['number', 'text', 'boolean'] as const
const scalar = Schema.Literals(scalars)
const parameter = taking({ name: identifier, type: scalar })
const parameters: Schema.Codec<readonly (typeof parameter.Type)[], unknown> = Schema.Array(parameter).check(
  Schema.isMinLength(1),
  Schema.isMaxLength(limits.parameters),
)
const signatureOf = taking({
  package: identifier,
  version: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(999999)),
  parameters,
  returns: scalar,
}).annotate({
  description:
    'Register AO_Package_Function_v1 with 1 to 8 typed scalar parameters. The formula can refer only to those parameters. Use a new version to change it.',
})

const calls = [
  'ABS',
  'ROUND',
  'ROUNDUP',
  'ROUNDDOWN',
  'MIN',
  'MAX',
  'SUM',
  'IF',
  'AND',
  'OR',
  'NOT',
  'LEN',
  'LOWER',
  'UPPER',
  'TRIM',
] as const
const operations = Schema.Literals(calls)
export const workbookRegistration = { signatureOf, limits, operations } as const
export const registeredFunction = Schema.optional(
  giving({
    ...signatureOf.fields,
    parameters: Schema.Array(giving({ name: identifier, type: word(scalars) })).check(
      Schema.isMinLength(1),
      Schema.isMaxLength(limits.parameters),
    ),
    returns: word(scalars),
    functions: Schema.Array(word(calls)).check(
      Schema.isMaxLength(operations.literals.length),
      Schema.makeFilter((items) => new Set(items).size === items.length),
    ),
    limits: giving({
      characters: Schema.Literal(limits.characters),
      tokens: Schema.Literal(limits.tokens),
      parameters: Schema.Literal(limits.parameters),
    }),
  }).annotate({
    description:
      'Verified scalar workbook registration, permitted calls in order of first use, and expression limits. Use the versioned name as a function in cell formulas.',
  }),
)
