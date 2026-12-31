import { asked, notDone, type Asked } from '@office/draw/editor/effect'
import { oneBy } from '@office/core'
import { Effect, Schema } from 'effect'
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

export function ask(
  given: {
    readonly text: string
    readonly selection: Selection | undefined
    readonly history: readonly Message[] | undefined
    readonly mode: 'read' | 'edit' | undefined
  },
  heard: (says: AgentSays) => void,
): Asked<void> {
  return Effect.gen(function* () {
    const answer = yield* asked(() =>
      fetch('/chat', {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(given),
      }),
    )
    if (!answer.ok || answer.body === null) return yield* notDone('The agent does not answer')
    const reader = answer.body.pipeThrough(new TextDecoderStream()).getReader(),
      next = asked(() => reader.read())
    let rest = ''
    for (let part = yield* next; !part.done; part = yield* next) {
      const lines = (rest + part.value).split('\n')
      rest = lines.pop() ?? ''
      for (const line of lines) heard(Schema.decodeUnknownSync(AgentSays)(JSON.parse(line)))
    }
  })
}
