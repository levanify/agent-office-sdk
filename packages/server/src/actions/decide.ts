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

interface Decision { readonly item: string; readonly choice: string; readonly why?: string | undefined }
interface Input { readonly id: string; readonly decisions: readonly Decision[]; readonly changeId: string }
const finished = (change: string): Answer => ({ body: { status: 'done', change }, did: { change } })

async function approve(work: Work, call: Call, input: Input, find: (action: string) => Carried | undefined): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id: input.id })
  if (its === undefined) return notThere()
  if (its.state !== 'waiting') return refuse('invalid', its.state === 'expired' ? 'This has waited for more than 24 hours. Ask again' : `This was ${its.state} already`)
  const [only, ...others] = input.decisions
  if (only?.item !== its.id || others.length > 0) return refuse('invalid', 'For an approval, send one decision with the same ID as its item')
  if (only.choice === 'decline') {
    await work.tx.tell(approval.decide, { id: its.id, state: 'declined', did: null })
    return finished(its.id)
  }
  if (only.choice !== 'approve') return refuse('invalid', 'The choice is "approve" or "decline"')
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
interface Chosen { readonly item: ReviewItem; readonly choice: string; readonly why: string }
interface InReview { readonly its: DraftRow; readonly chosen: readonly Chosen[] }
type Check = (chosen: Chosen) => Refusal | undefined
async function inReview(work: Work, { id, decisions }: Input, more: readonly string[], checkFor: (its: DraftRow) => Promise<Check>): Promise<InReview | Refusal> {
  const found = await underReview(work, id)
  if (isRefusal(found)) return found
  const { its, open } = found, items = new Map((await work.tx.all(reviewItem.of, { draft: its.id })).map((i) => [i.id, i])), check = await checkFor(its), chosen: Chosen[] = []
  if (its.state !== 'review') return refuse('invalid', 'This draft is not under review')
  if (new Set(decisions.map((d) => d.item)).size < decisions.length) return refuse('invalid', 'Name every item only once')
  const read = ({ item: which, choice, why = '' }: Decision): Chosen | Refusal => {
    const item = items.get(which)
    if (item === undefined) return refuse('changed_since', 'This clash has changed since it was shown, or it is gone. Look at the draft again')
    if (!open.includes(item.artifact_id)) return notThere()
    const choices = [...item.shown.choices, ...more], its2 = { item, choice, why: why.trim() }
    return choices.includes(choice) ? check(its2) ?? its2 : refuse('invalid', `The choice is ${choices.map((c) => `"${c}"`).join(' or ')}. To do something else, change or close the draft`)
  }
  for (const [at, decision] of decisions.entries()) {
    const one = read(decision)
    if (isRefusal(one)) return decisions.length === 1 ? one : refuse(one.refused, `Decision ${at + 1}, so none of them counts: ${one.message}`)
    chosen.push(one)
  }
  return { its, chosen }
}
const wholeOf = ({ id, decisions }: Input): Decision | undefined => decisions.find((d) => d.item === id)
async function choose(work: Work, input: Input): Promise<Answer | Refusal> {
  const whole = wholeOf(input)
  if (whole !== undefined) return input.decisions.length > 1 ? refuse('invalid', 'Hand a whole review over, or take it back, in a call of its own') : await whoDecides(work, input.id, whole.choice) ?? finished(input.id)
  const found = await inReview(work, input, [], () => Promise.resolve(() => undefined))
  if (isRefusal(found)) return found
  for (const { item, choice } of found.chosen) await work.tx.tell(reviewItem.choose, { id: item.id, draft: found.its.id, choice })
  return decided(found.its.id, found.chosen.length)
}
const decided = (draft: string, count: number): Answer => ({ body: { status: 'done', change: draft, decided: count }, did: { change: draft, decided: count } })
const suggested = (call: Call, file: string, draft: string, count: number): Answer => ({ body: { status: 'suggested', reviewUrl: addressToReview(call.desk.origin, file, draft), decided: count }, did: { file, draft, decided: count } })
async function fromAgent(work: Work, call: Call, input: Input): Promise<Answer | Refusal> {
  if (input.id.startsWith('p_')) return refuse('not_allowed', 'Only a person can approve or decline, on our own page')
  if (wholeOf(input) !== undefined) return refuse('not_allowed', 'Only a person can hand a review over or take it back, on our own page')
  const { app_name: app, person } = call.who
  let handed: Handover | undefined
  const found = await inReview(work, input, [cannotTell], async (its) => {
    handed = await handoverOf(work, its)
    return ({ item, why }) => {
      if (item.choice !== null) return refuse('invalid', 'This is decided already. Only a person can change it')
      if (handed === undefined) return undefined
      if (item.suggestion?.choice === cannotTell) return refuse('not_allowed', 'An agent could not tell which is right, so a person decides this one')
      return why === '' ? refuse('invalid', 'Say in "why" how you know. The person reads it') : undefined
    }
  })
  if (isRefusal(found)) return found
  const { its, chosen } = found, left: ReviewItem[] = []
  for (const { item, choice, why } of chosen) {
    const at = { id: item.id, draft: its.id }
    if (handed !== undefined && choice !== cannotTell) {
      const agent: ByAgent = { app, why, handedBy: handed.person }
      await work.tx.tell(reviewItem.letAgent, { ...at, choice, agent: JSON.stringify(agent) })
      continue
    }
    const suggestion: Suggestion = { choice, why: why === '' ? undefined : why, by: agentFor(app, person) }
    await work.tx.tell(reviewItem.suggest, { ...at, suggestion: JSON.stringify(suggestion) })
    left.push(item)
  }
  const [first] = left
  return first === undefined ? decided(its.id, chosen.length) : suggested(call, first.artifact_id, its.id, chosen.length - left.length)
}
export const decideWith = (find: (action: string) => Carried | undefined): Carried => carry(actions.decide, {
  run: (work: Work, call: Call, input: Input) => (input.id.startsWith('p_') ? approve(work, { ...call, changeId: call.changeId === '' ? freshId('x') : call.changeId }, input, find) : choose(work, input)),
  byAgent: fromAgent,
  again: (_work, call, _input, did) => Promise.resolve(typeof did['draft'] === 'string' && typeof did['file'] === 'string' ? suggested(call, did['file'], did['draft']) : finished(String(did['change']))),
})
