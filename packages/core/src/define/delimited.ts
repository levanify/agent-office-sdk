import { z } from 'zod'
import { taking } from './action.ts'

const encoding = z
  .enum(['utf-8', 'utf-16le'])
  .describe('UTF-8 accepts an optional byte order mark. UTF-16LE requires its mark. Both downloads include one.')
const locale = z
  .enum(['en-US', 'de-DE'])
  .describe('Read and write decimal numbers with a period for en-US or a comma for de-DE.')
export const delimitedOutput = taking({ encoding, locale })
export const delimitedInput = taking({ delimiter: z.enum(['comma', 'tab']), encoding, locale })
export type DelimitedOutput = Readonly<z.output<typeof delimitedOutput>>
export type DelimitedInput = Readonly<z.output<typeof delimitedInput>>
