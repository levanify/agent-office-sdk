import { oneBy } from '@office/core'
import { Schema } from 'effect'

const AgentSays = oneBy('kind', [
  Schema.Struct({ kind: Schema.Literal('error'), text: Schema.String }),
  Schema.Struct({ kind: Schema.Literal('text'), text: Schema.String }),
  Schema.Struct({
    kind: Schema.Literal('file'),
    id: Schema.String,
    type: Schema.Literals(['spreadsheet', 'deck', 'document']),
    title: Schema.String,
    place: Schema.String,
    did: Schema.String,
  }),
  Schema.Struct({ kind: Schema.Literal('request'), request: Schema.String }),
])
export type AgentSays = typeof AgentSays.Type
export type TouchedFile = Extract<AgentSays, { readonly kind: 'file' }>

export const readSaying = (line: string): AgentSays => Schema.decodeUnknownSync(AgentSays)(JSON.parse(line))
