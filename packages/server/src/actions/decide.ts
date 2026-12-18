import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import { NeedsPerson, type Work } from '../artifacts/keeper.ts'
import { approval } from '../store/approval.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { reviewItem } from '../store/review-item.ts'
import { freshId } from '../store/together/transaction.ts'
import { mayOpenDraft } from './edit.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'

interface Input { readonly id: string; readonly item: string; readonly choice: string; readonly changeId: string }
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
  const ready = find(its.action)?.read(its.asked)
  if (ready === undefined || isRefusal(ready)) return refuse('changed_since', 'This cannot be done any more. Ask again')
  const asked: Call = { ...call, request: its.request_id, seen: ready.envelope.seen ?? [], changeId: ready.envelope.changeId ?? call.changeId, connection: its.session_id, via: its.session_id === call.who.session_id ? 'web' : 'agent', approved: { id: its.id, based: its.based_on } }
  try {
    const answer = await ready.run(work, asked)
    if (isRefusal(answer)) return answer
    if (await work.tx.tell(approval.decide, { id: its.id, state: 'approved', did: JSON.stringify(answer.did ?? {}) }) !== 1) throw new Error('This was decided twice')
    const change = answer.body['change']
    return finished(typeof change === 'string' ? change : its.id)
  } catch (error) {
    if (error instanceof NeedsPerson) return refuse('changed_since', 'What this would do has changed since it was asked for, so nothing was done. Ask again')
    throw error
  }
}
async function choose(work: Work, input: Input): Promise<Answer | Refusal> {
  const its = await work.tx.one(draft.one, { id: input.id }), item = its === undefined ? undefined : (await work.tx.all(reviewItem.of, { draft: its.id })).find((i) => i.id === input.item)
  if (its === undefined || item === undefined) return notThere()
  for (const part of await work.tx.all(draftFile.of, { draft: its.id })) {
    const opened = work.file(part.artifact_id, 'main', 'source'), no = isRefusal(opened) ? opened : mayOpenDraft(its, opened) ?? (part.artifact_id === item.artifact_id ? needs(opened.role, 'editor') : undefined)
    if (no !== undefined && part.artifact_id === item.artifact_id) return no
  }
  if (its.state !== 'review') return refuse('invalid', 'This draft is not under review')
  const only = /^(relied|error|edit) /.test(item.place) || item.why.startsWith('Both sides changed what'), may = only ? ['draft'] : ['main', 'draft']
  if (!may.includes(input.choice)) return refuse('invalid', only ? 'The choice is "draft", to go on with it. To leave it out, change or close the draft' : 'The choice is "main" or "draft"')
  await work.tx.tell(reviewItem.choose, { id: item.id, draft: its.id, choice: input.choice })
  return finished(item.id)
}
export const decideWith = (find: (action: string) => Carried | undefined): Carried => carry(actions.decide, {
  run: (work: Work, call: Call, input: Input) => (input.id.startsWith('p_') ? approve(work, { ...call, changeId: call.changeId === '' ? freshId('x') : call.changeId }, input, find) : choose(work, input)),
  again: (_work, _call, _input, did) => Promise.resolve(finished(String(did['change']))),
})
