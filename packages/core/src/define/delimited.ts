import * as Schema from 'effect/Schema'
import { taking } from './action.ts'

const encoding = Schema.Literals(['utf-8', 'utf-16le']).annotate({
  description: 'UTF-8 accepts an optional byte order mark. UTF-16LE requires its mark. Both downloads include one.',
})
const locale = Schema.Literals(['en-US', 'de-DE']).annotate({
  description: 'Read and write decimal numbers with a period for en-US or a comma for de-DE.',
})
export const delimitedOutput = taking({ encoding, locale })
export const delimitedInput = taking({ delimiter: Schema.Literals(['comma', 'tab']), encoding, locale })
export type DelimitedOutput = Readonly<typeof delimitedOutput.Type>
export type DelimitedInput = Readonly<typeof delimitedInput.Type>
