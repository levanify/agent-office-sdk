import { z } from 'zod'
import { giving } from './action.ts'

export const documentSection = giving({
  number: z.int().positive(),
  paper: giving({ width: z.number().positive(), height: z.number().positive() }),
  direction: z.enum(['portrait', 'landscape']),
  margins: giving({
    top: z.number(),
    bottom: z.number(),
    left: z.number(),
    right: z.number(),
    header: z.number(),
    footer: z.number(),
  }),
  gutter: z.number(),
  gutterSide: z.enum(['left', 'right']),
  mirrored: z.boolean(),
  columns: z.array(giving({ width: z.number().positive(), after: z.number() })).nonempty(),
  columnLine: z.boolean(),
  starts: z.enum(['next page', 'same page', 'even page', 'odd page', 'next column']),
  pageNumbers: giving({ look: z.enum(['1', 'i', 'I', 'a', 'A']), start: z.int().optional() }),
  runningHeads: z.array(
    giving({
      kind: z.enum(['header', 'footer']),
      pages: z.enum(['others', 'first', 'even']),
      text: z.string(),
      inherited: z.boolean(),
    }),
  ),
}).describe('Page setup of a document section in points. An inherited header or footer comes from the section before')
export const wordCount = giving({
  words: z.int().nonnegative(),
  characters: z.int().nonnegative(),
  withoutSpaces: z.int().nonnegative(),
})
