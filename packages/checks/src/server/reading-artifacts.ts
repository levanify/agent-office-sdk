import { expect } from 'vitest'
import type { Reply } from '@office/server'
import type { Refusal } from '@office/core'
import { textEntry } from './linked-values.ts'
import { idIn, listIn, numberIn, type Caller } from './test-office.ts'
export const texts = async (
  who: Caller,
  id: string,
  more: Readonly<Record<string, unknown>> = {},
): Promise<readonly string[]> => listIn(await who.read(id, more), 'text', textEntry).map((t) => t.text)
export const bytesAt = async (reply: Reply): Promise<Uint8Array> => {
  const answer = await fetch(idIn(reply, 'url'))
  expect(answer.status).toBe(200)
  return new Uint8Array(await answer.arrayBuffer())
}
export const send = (who: Caller, id: string, look: Reply, edits: readonly object[]): Promise<Reply | Refusal> =>
  who.send('edit', {
    id,
    changeId: who.changeId(),
    request: idIn(look, 'request'),
    seen: [idIn(look, 'seen')],
    reliedOn: [idIn(look, 'seen')],
    baseRevision: numberIn(look),
    edits,
  })
