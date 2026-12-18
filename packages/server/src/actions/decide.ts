import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { notThere } from '../access/roles.ts'
import { NeedsDraft, NeedsPerson, type Work } from '../artifacts/keeper.ts'
import { approval } from '../store/approval.ts'
import type { DraftRow } from '../store/draft.ts'
import { request } from '../store/request.ts'
import { cannotTell, reviewItem, type ByAgent, type ReviewItem, type Suggestion } from '../store/review-item.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressToReview } from './address.ts'
import { handoverOf, underReview, whoDecides } from './handing-over.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { agentFor } from './past.ts'

interface Input { readonly id: string; readonly item: string; readonly choice: string; readonly why?: string | undefined; readonly changeId: string }
const finished = (change: string): Answer => ({ body: { status: 'done', change }, did: { change } })

async function approve(work: Work, call: Call, input: Input, find: (action: string) => Carried | undefined): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id: input.id })
  if (its === undefined) return notThere()
  if (its.state !== 'waiting') return refuse('invalid', its.state === 'expired' ? 'This has waited for more than 24 hours. Ask again' : `This was ${its.state} already`)
  if (input.choice === 'decline') {
    await work.tx.tell(approval.decide, { id: its.id, state: 'declined', did: null })
    return finished(its.id)
  }
  if (input.choice !== 'approve') return refuse('invalid', 'The choice is "approve" or "decline"')
  if ((await work.tx.one(request.open, { id: its.request_id }))?.open !== true) return refuse('request_closed', 'The request that this belongs to was taken back, so nothing can be added to it')
  const ready = find(its.action)?.read(its.asked)
  if (ready === undefined || isRefusal(ready)) return refuse('changed_since', 'This cannot be done any more. Ask again')
  const asked: Call = { ...call, request: its.request_id, seen: ready.envelope.seen ?? [], changeId: ready.envelope.changeId ?? call.changeId, connection: its.session_id, via: its.session_id === call.who.session_id ? 'web' : 'agent', approved: { id: its.id, based: its.based_on } }
  try {
    const answer = await (its.instead === null ? ready.run(work, asked) : ready.asDraft(work, asked, refuse(its.instead.refused, its.instead.message)))
    if (isRefusal(answer)) return answer
    if (await work.tx.tell(approval.decide, { id: its.id, state: 'approved', did: JSON.stringify(answer.did ?? {}) }) !== 1) throw new Error('This was decided twice')
    const change = answer.body['change']
    return finished(typeof change === 'string' ? change : its.id)
  } catch (error) {
    if (error instanceof NeedsPerson || error instanceof NeedsDraft) return refuse('changed_since', 'What this would do has changed since it was asked for, so nothing was done. Ask again')
    throw error
  }
}
interface InReview { readonly its: DraftRow; readonly item: ReviewItem }
async function inReview(work: Work, input: Input, more: readonly string[] = []): Promise<InReview | Refusal> {
  const found = await underReview(work, input.id)
  if (isRefusal(found)) return found
  const { its, open } = found, item = (await work.tx.all(reviewItem.of, { draft: its.id })).find((i) => i.id === input.item)
  if (item === undefined) return refuse('changed_since', 'This clash has changed since it was shown, or it is gone. Look at the draft again')
  if (!open.includes(item.artifact_id)) return notThere()
  if (its.state !== 'review') return refuse('invalid', 'This draft is not under review')
  const choices = [...item.shown.choices, ...more]
  return choices.includes(input.choice) ? { its, item } : refuse('invalid', `The choice is ${choices.map((c) => `"${c}"`).join(' or ')}. To do something else, change or close the draft`)
}
const isWhole = (input: Input): boolean => input.item === input.id
async function choose(work: Work, input: Input): Promise<Answer | Refusal> {
  if (isWhole(input)) return await whoDecides(work, input.id, input.choice) ?? finished(input.id)
  const found = await inReview(work, input)
  if (isRefusal(found)) return found
  await work.tx.tell(reviewItem.choose, { id: found.item.id, draft: found.its.id, choice: input.choice })
  return finished(found.item.id)
}
const suggested = (call: Call, file: string, id: string): Answer => ({ body: { status: 'suggested', reviewUrl: addressToReview(call.desk.origin, file, id) }, did: { file, draft: id } })
async function fromAgent(work: Work, call: Call, input: Input): Promise<Answer | Refusal> {
  if (input.id.startsWith('p_')) return refuse('not_allowed', 'Only a person can approve or decline, on our own page')
  if (isWhole(input)) return refuse('not_allowed', 'Only a person can hand a review over or take it back, on our own page')
  const found = await inReview(work, input, [cannotTell])
  if (isRefusal(found)) return found
  const { its, item } = found, at = { id: item.id, draft: its.id }, app = call.who.app_name, handed = await handoverOf(work, its), why = input.why?.trim() ?? ''
  if (item.choice !== null) return refuse('invalid', 'This is decided already. Only a person can change it')
  if (handed !== undefined && item.suggestion?.choice === cannotTell) return refuse('not_allowed', 'An agent could not tell which is right, so a person decides this one')
  if (handed !== undefined && why === '') return refuse('invalid', 'Say in "why" how you know. The person reads it')
  if (handed !== undefined && input.choice !== cannotTell) {
    const agent: ByAgent = { app, why, handedBy: handed.person }
    await work.tx.tell(reviewItem.letAgent, { ...at, choice: input.choice, agent: JSON.stringify(agent) })
    return finished(item.id)
  }
  const suggestion: Suggestion = { choice: input.choice, why: input.why, by: agentFor(app, call.who.person) }
  await work.tx.tell(reviewItem.suggest, { ...at, suggestion: JSON.stringify(suggestion) })
  return suggested(call, item.artifact_id, its.id)
}
export const decideWith = (find: (action: string) => Carried | undefined): Carried => carry(actions.decide, {
  run: (work: Work, call: Call, input: Input) => (input.id.startsWith('p_') ? approve(work, { ...call, changeId: call.changeId === '' ? freshId('x') : call.changeId }, input, find) : choose(work, input)),
  byAgent: fromAgent,
  again: (_work, call, _input, did) => Promise.resolve(typeof did['draft'] === 'string' && typeof did['file'] === 'string' ? suggested(call, did['file'], did['draft']) : finished(String(did['change']))),
})
