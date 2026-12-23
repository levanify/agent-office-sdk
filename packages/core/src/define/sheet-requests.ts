import { z } from 'zod'
import { giving, taking, word } from './action.ts'

const predicates = ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual'] as const
const filterColour = z
  .string()
  .regex(/^#[0-9a-fA-F]{6}$/)
  .optional()
const condition = z.strictObject({
  is: z.enum(predicates),
  value: z.union([z.string(), z.number()]).describe('In text, * stands for any letters and ? for one'),
})
export const FilterAsk = z.strictObject({
  fill: filterColour,
  font: filterColour,
  column: z.string().min(1).max(300).describe('The heading of the column, or its letter'),
  values: z
    .array(z.union([z.string(), z.number()]))
    .max(10_000)
    .optional()
    .describe('Show only these, as the cells show them'),
  blanks: z.boolean().optional().describe('Show empty cells too'),
  conditions: z.array(condition).min(1).max(2).optional(),
  both: z.boolean().optional().describe('true when both conditions must hold'),
  top: z.int().min(1).max(500).optional().describe('Show only the largest numbers, such as 10'),
})
export type FilterAsk = z.infer<typeof FilterAsk>
export const filterView = taking({ name: z.string().trim().min(1).max(80), columns: z.array(FilterAsk).min(1).max(64) })
export type FilterView = z.infer<typeof filterView>
export const shownFilter = giving({
  ...filterView.shape,
  columns: z
    .array(
      giving({
        ...FilterAsk.shape,
        conditions: z
          .array(giving({ ...condition.shape, is: word(predicates) }))
          .min(1)
          .max(2)
          .optional(),
      }),
    )
    .min(1)
    .max(64),
})
export const duplicateKeys = taking({
  keys: z
    .array(z.string().regex(/^[a-zA-Z]{1,3}$/))
    .min(1)
    .max(64),
  keep: z.enum(['first', 'last']).optional(),
  headings: z.boolean().optional(),
  matchCase: z.boolean().optional(),
})
export type DuplicateKeys = z.infer<typeof duplicateKeys>
export const splitFields = taking({
  delimiter: z.string().min(1).max(32),
  quote: z.string().max(1).optional(),
  destination: z.string().min(1).max(500).optional(),
})
export type SplitFields = z.infer<typeof splitFields>
export const cellFind = taking({
  text: z.string().min(1).max(10_000),
  inside: z.enum(['value', 'shown', 'formula']),
  matchCase: z.boolean().optional(),
  wholeCell: z.boolean().optional(),
})
export type CellFind = z.infer<typeof cellFind>
