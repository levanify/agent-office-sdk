import { oneBy } from '@office/core'
import { Schema } from 'effect'
import type { Selection } from '@office/react'

export interface Message {
  readonly role: 'assistant' | 'user'
  readonly content: string
}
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

export async function* ask(
  text: string,
  selection: Selection | undefined,
  history?: readonly Message[],
  mode?: 'read' | 'edit',
): AsyncGenerator<AgentSays> {
  const answer = await fetch('/chat', {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ text, selection, history, mode }),
  })
  if (!answer.ok || answer.body === null) throw new Error('The agent does not answer')
  const reader = answer.body.pipeThrough(new TextDecoderStream()).getReader()
  let rest = ''
  for (let part = await reader.read(); !part.done; part = await reader.read()) {
    const lines = (rest + part.value).split('\n')
    rest = lines.pop() ?? ''
    for (const line of lines) yield Schema.decodeUnknownSync(AgentSays)(JSON.parse(line))
  }
}
