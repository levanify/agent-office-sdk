import { asked, notDone, type Asked } from '@office/draw/editor/effect'
import { Effect } from 'effect'
import type { Selection } from '@office/react'
import type { AgentSays } from './saying.ts'

export interface Message {
  readonly role: 'assistant' | 'user'
  readonly content: string
}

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
    const { readSaying } = yield* asked(() => import('./saying.ts'))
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
      for (const line of lines) heard(readSaying(line))
    }
  })
}
