import { taking, writes } from '../define/action.ts'
import { answered, basis, callId, id, version } from '../define/fields.ts'

export const restore = writes({
  role: 'editor',
  does: 'Go back to an old version, or bring something back from the bin',
  input: taking({ id, revision: version.optional(), baseRevision: version, changeId: callId, ...basis }),
  reply: answered,
})
