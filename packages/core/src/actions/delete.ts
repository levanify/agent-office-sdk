import { needsPerson, taking } from '../define/action.ts'
import { answered, basis, callId, id } from '../define/fields.ts'

export const delete_ = needsPerson({
  role: 'owner',
  does: 'Move to the bin for 30 days',
  input: taking({ id, changeId: callId, ...basis }),
  reply: answered,
})
