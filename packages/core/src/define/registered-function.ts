import { z } from 'zod'
import { giving, word } from './action.ts'
const limits = { characters: 512, tokens: 128, parameters: 8 } as const
const identifier = z.string().regex(/^[A-Za-z][A-Za-z0-9]{0,23}$/)
const scalars = ['number', 'text', 'boolean'] as const
const scalar = z.enum(scalars)
const parameter = z.strictObject({ name: identifier, type: scalar })
const parameters: z.ZodType<readonly z.output<typeof parameter>[]> = z.array(parameter).min(1).max(limits.parameters)
const signatureOf = z
  .strictObject({
    package: identifier,
    version: z.int().min(1).max(999999),
    parameters,
    returns: scalar,
  })
  .describe(
    'Register AO_Package_Function_v1 with 1 to 8 typed scalar parameters. The formula can refer only to those parameters. Use a new version to change it.',
  )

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
const operations = z.enum(calls)
export const workbookRegistration = { signatureOf, limits, operations } as const
export const registeredFunction = giving({
  ...signatureOf.shape,
  parameters: z
    .array(giving({ name: identifier, type: word(scalars) }))
    .min(1)
    .max(limits.parameters),
  returns: word(scalars),
  functions: z
    .array(word(calls))
    .max(operations.options.length)
    .refine((items) => new Set(items).size === items.length),
  limits: giving({
    characters: z.literal(limits.characters),
    tokens: z.literal(limits.tokens),
    parameters: z.literal(limits.parameters),
  }),
})
  .optional()
  .describe(
    'Verified scalar workbook registration, permitted calls in order of first use, and expression limits. Use the versioned name as a function in cell formulas.',
  )
