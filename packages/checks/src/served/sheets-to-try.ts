import type { Refusal } from '@office/core'
import type { Reply } from '@office/server'
import { idIn, numberIn, type Caller } from '../server/test-office.ts'

export const send = (
  who: Caller,
  id: string,
  look: Reply,
  edits: readonly object[],
  base = numberIn(look),
): Promise<Reply | Refusal> =>
  who.send('edit', {
    id,
    changeId: who.changeId(),
    request: idIn(look, 'request'),
    seen: [idIn(look, 'seen')],
    reliedOn: [idIn(look, 'seen')],
    baseRevision: base,
    edits,
  })
