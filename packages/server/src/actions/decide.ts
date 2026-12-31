import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { changesFiles } from '../access/licence-rule.ts'
import { needs, notThere } from '../access/roles.ts'
import { stillStands } from '../access/still-stands.ts'
import { NeedsDraft, NeedsPerson, type Work } from '../artifacts/keeper.ts'
import { endSignature } from '../artifacts/save.ts'
import { approval } from '../store/approval.ts'
import type { DraftRow } from '../store/draft.ts'
import { agentFor } from '../store/person.ts'
import { request } from '../store/request.ts'
import { cannotTell, reviewItem, type ByAgent, type ReviewItem, type Suggestion } from '../store/review-item.ts'
import { freshId } from '../store/together/transaction.ts'
import { addressToReview } from './address.ts'
import { nothingChanged } from './coming-back.ts'
import { comesFrom } from './draft-reading.ts'
import { authorOf } from './edit.ts'
import { handoverOf, underReview, whoDecides } from './handing-over.ts'
import { answered, carry, type Answer, type Call, type Carried } from './handler.ts'

interface Decision {
  readonly item: string
  readonly choice: string
  readonly why?: string | undefined
}
interface Input {
  readonly id: string
  readonly decisions: readonly Decision[]
  readonly changeId: string
}
const signature = 'signature'
const endsIt = Effect.fn('endsIt')(function* (
  work: Work,
  call: Call,
  { id, decisions }: Input,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const [only, ...others] = decisions,
    opened = yield* work.file(id, 'main', 'save')
  if (isRefusal(opened)) return opened
  const no = needs(opened.role, 'editor')
  if (no !== undefined) return no
  if (only?.item !== signature || only.choice !== 'end' || others.length > 0)
    return refuse('invalid', `For a signed file, send one decision: the item "${signature}" with the choice "end"`)
  if (opened.row.gone) return refuse('deleted', 'This file is in the bin')
  if (opened.row.signature !== 'holds') return finished(nothingChanged)
  const change = yield* endSignature(work, opened, authorOf(call))
  return isRefusal(change) ? change : finished(change.id)
})
const finished = (change: string): Answer => answered({ status: 'done', change }, [])

const approve = Effect.fn('approve')(function* (
  work: Work,
  call: Call,
  input: Input,
  find: (action: string) => Carried | undefined,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const its = yield* work.tx.one(approval.one, { id: input.id })
  if (its === undefined || !(yield* stillStands(work.tx, its.rests))) return notThere()
  if (its.state !== 'waiting')
    return refuse(
      'invalid',
      its.state === 'expired' ? 'This has waited for more than 24 hours. Ask again' : `This was ${its.state} already`,
    )
  const [only, ...others] = input.decisions
  if (only?.item !== its.id || others.length > 0)
    return refuse('invalid', 'For an approval, send one decision with the same ID as its item')
  if (only.choice === 'decline') {
    yield* work.tx.tell(approval.decide, { id: its.id, state: 'declined', did: null })
    return finished(its.id)
  }
  if (only.choice !== 'approve') return refuse('invalid', 'The choice is "approve" or "decline"')
  if ((yield* work.tx.one(request.open, { id: its.request_id }))?.open !== true)
    return refuse('request_closed', 'The request that this belongs to was taken back, so nothing can be added to it')
  const ready = find(its.action)?.read(its.asked)
  if (ready === undefined || isRefusal(ready)) return refuse('changed_since', 'This cannot be done any more. Ask again')
  const { right } = work.world,
    ended = changesFiles(its.action, ready.input) ? right.refusal(right.arrival(), call.who) : undefined
  if (ended !== undefined) return ended
  const asked: Call = {
    ...call,
    request: its.request_id,
    seen: ready.envelope.seen ?? [],
    changeId: ready.envelope.changeId ?? call.changeId,
    connection: its.session_id,
    via: its.session_id === call.who.session_id ? 'web' : 'agent',
    approved: { id: its.id, based: its.based_on },
  }
  const carriedOut = Effect.gen(function* () {
    const answer = yield* its.instead === null
      ? ready.run(work, asked)
      : ready.asDraft(work, asked, refuse(its.instead.refused, its.instead.message))
    if (isRefusal(answer)) return answer
    if (
      (yield* work.tx.tell(approval.decide, {
        id: its.id,
        state: 'approved',
        did: JSON.stringify(answer.did ?? { rests: [] }),
      })) !== 1
    )
      throw new Error('This was decided twice')
    const change = answer.body['change']
    return finished(typeof change === 'string' ? change : its.id)
  })
  return yield* Effect.catch(carriedOut, (error) =>
    error instanceof NeedsPerson || error instanceof NeedsDraft
      ? Effect.succeed(
          refuse(
            'changed_since',
            'What this would do has changed since it was asked for, so nothing was done. Ask again',
          ),
        )
      : Effect.fail(error),
  )
})
interface Chosen {
  readonly item: ReviewItem
  readonly choice: string
  readonly why: string
}
interface InReview {
  readonly its: DraftRow
  readonly chosen: readonly Chosen[]
}
function allOrNone<T, U>(decisions: readonly T[], read: (one: T) => U | Refusal): readonly U[] | Refusal {
  const all: U[] = []
  for (const [at, decision] of decisions.entries()) {
    const one = read(decision)
    if (isRefusal(one))
      return decisions.length === 1
        ? one
        : refuse(one.refused, `Decision ${at + 1}, so none of them counts: ${one.message}`)
    all.push(one)
  }
  return all
}
const inReview = Effect.fn('inReview')(function* (
  work: Work,
  { id, decisions }: Input,
  more: readonly string[] = [],
): Effect.fn.Return<InReview | Refusal, Trouble> {
  const found = yield* underReview(work, id)
  if (isRefusal(found)) return found
  const { its, open } = found,
    items = new Map((yield* work.tx.all(reviewItem.of, { draft: its.id })).map((i) => [i.id, i]))
  if (its.state !== 'review') return refuse('invalid', 'This draft is not under review')
  if (new Set(decisions.map((d) => d.item)).size < decisions.length)
    return refuse('invalid', 'Name every item only once')
  const sources = new Set<string>()
  for (const file of new Set([...items.values()].flatMap(comesFrom)))
    if (!isRefusal(yield* work.about(file))) sources.add(file)
  const chosen = allOrNone<Decision, Chosen>(decisions, ({ item: which, choice, why = '' }) => {
    const item = items.get(which)
    if (item === undefined)
      return refuse(
        'changed_since',
        'This clash has changed since it was shown, or it is gone. Look at the draft again',
      )
    if (!open.includes(item.artifact_id)) return notThere()
    if (comesFrom(item).some((f) => !sources.has(f)))
      return refuse(
        'not_allowed',
        'This number comes from a file that you cannot open. Somebody who may open both files decides here',
      )
    const choices = [...item.shown.choices, ...more]
    return choices.includes(choice)
      ? { item, choice, why: why.trim() }
      : refuse(
          'invalid',
          `The choice is ${choices.map((c) => `"${c}"`).join(' or ')}. To do something else, change or close the draft`,
        )
  })
  return isRefusal(chosen) ? chosen : { its, chosen }
})
const decided = (draft: string, count: number): Answer =>
  answered({ status: 'done', change: draft, decided: count }, [])
const suggested = (call: Call, file: string, draft: string, count: number): Answer =>
  answered({ status: 'suggested', reviewUrl: addressToReview(call.desk.origin, file, draft), decided: count }, [
    { id: file, draft, role: 'editor' },
  ])
const wholeOf = ({ id, decisions }: Input): Decision | undefined => decisions.find((d) => d.item === id)
const choose = Effect.fn('choose')(function* (work: Work, input: Input): Effect.fn.Return<Answer | Refusal, Trouble> {
  const whole = wholeOf(input)
  if (whole !== undefined)
    return input.decisions.length > 1
      ? refuse('invalid', 'Hand a whole review over, or take it back, in a call of its own')
      : ((yield* whoDecides(work, input.id, whole.choice)) ?? finished(input.id))
  const found = yield* inReview(work, input)
  if (isRefusal(found)) return found
  for (const { item, choice } of found.chosen)
    yield* work.tx.tell(reviewItem.choose, { id: item.id, draft: found.its.id, choice })
  return decided(found.its.id, found.chosen.length)
})
const mayNotChoose = ({ item, why }: Chosen, isHanded: boolean): Refusal | undefined => {
  if (item.choice !== null) return refuse('invalid', 'This is decided already. Only a person can change it')
  if (isHanded && item.suggestion?.choice === cannotTell)
    return refuse('not_allowed', 'An agent could not tell which is right, so a person decides this one')
  return isHanded && why === '' ? refuse('invalid', 'Say in "why" how you know. The person reads it') : undefined
}
const fromAgent = Effect.fn('fromAgent')(function* (
  work: Work,
  call: Call,
  input: Input,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  if (input.id.startsWith('p_')) return refuse('not_allowed', 'Only a person can approve or decline, on our own page')
  if (input.id.startsWith('a_'))
    return refuse('not_allowed', 'Only a person can end a signature. Send your edit, and the person is asked')
  if (wholeOf(input) !== undefined)
    return refuse('not_allowed', 'Only a person can hand a review over or take it back, on our own page')
  const found = yield* inReview(work, input, [cannotTell])
  if (isRefusal(found)) return found
  const { its } = found,
    handed = yield* handoverOf(work, its),
    { app_name: app, person } = call.who,
    chosen = allOrNone(found.chosen, (one) => mayNotChoose(one, handed !== undefined) ?? one)
  if (isRefusal(chosen)) return chosen
  const left: ReviewItem[] = []
  for (const { item, choice, why } of chosen) {
    if (handed !== undefined && choice !== cannotTell) {
      const agent: ByAgent = { app, why, handedBy: handed.person }
      yield* work.tx.tell(reviewItem.letAgent, { id: item.id, draft: its.id, choice, agent: JSON.stringify(agent) })
    } else {
      const suggestion: Suggestion = { choice, by: agentFor(app, person), ...(why === '' ? {} : { why }) }
      yield* work.tx.tell(reviewItem.suggest, { id: item.id, draft: its.id, suggestion: JSON.stringify(suggestion) })
      left.push(item)
    }
  }
  const [first] = left,
    count = chosen.length - left.length
  return first === undefined ? decided(its.id, count) : suggested(call, first.artifact_id, its.id, count)
})
export const decideWith = (find: (action: string) => Carried | undefined): Carried =>
  carry(actions.decide, {
    run: (work: Work, call: Call, input: Input) =>
      input.id.startsWith('a_')
        ? endsIt(work, call, input)
        : input.id.startsWith('p_')
          ? approve(work, { ...call, changeId: call.changeId === '' ? freshId('x') : call.changeId }, input, find)
          : choose(work, input),
    byAgent: fromAgent,
  })
