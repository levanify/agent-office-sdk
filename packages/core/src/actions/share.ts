import { needsPerson, taking } from '../define/action.ts'
import { answered, basis, callId, id, moving } from '../define/fields.ts'

export const share = needsPerson({
  role: 'owner',
  does: 'Give, change or remove access, or move to another workspace',
  input: taking({ id, change: moving, changeId: callId, ...basis }),
  reply: answered,
})
