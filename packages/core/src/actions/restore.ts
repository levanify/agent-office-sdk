import { z } from 'zod'
import { forms, giving, taking, writes } from '../define/action.ts'
import { answer, basis, callId, id, outcome, status, taken, version, told, toldFields } from '../define/fields.ts'

export const restore = writes({
  role: 'editor',
  does: 'Go back to an old version, or bring something back from the bin',
  input: taking({ id, revision: version.optional(), baseRevision: version, changeId: callId, ...basis }),
  reply: giving({ status, ...taken, revision: z.int().optional(), approvalUrl: z.string().optional(), ...told, ...answer }).meta(forms('status', outcome, ['revision?', ...toldFields])),
})
