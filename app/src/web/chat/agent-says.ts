import { z } from 'zod'
import type { Selection } from '@office/react'

export interface Message {
  readonly role: 'assistant' | 'user'
  readonly content: string
}
const AgentSays = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('error'), text: z.string() }),
  z.object({ kind: z.literal('text'), text: z.string() }),
  z.object({
    kind: z.literal('file'),
    id: z.string(),
    type: z.enum(['spreadsheet', 'deck', 'document', 'board']),
    title: z.string(),
    place: z.string(),
    did: z.string(),
  }),
  z.object({ kind: z.literal('request'), request: z.string() }),
])
export type AgentSays = z.infer<typeof AgentSays>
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
    for (const line of lines) yield AgentSays.parse(JSON.parse(line))
  }
}
