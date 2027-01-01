import type { DatabaseTrouble } from '../store/db/trouble.ts'
import type { Trouble, WorkTrouble } from '../artifacts/trouble.ts'
import { Effect, Result, Schema } from 'effect'
import { giving, readAs, isRefusal, refuse, type ActionName, type Refusal } from '@office/core'
import { type NeedsPerson, type Opener, type Work } from '../artifacts/keeper.ts'
import { changesFiles } from '../access/licence-rule.ts'
import { notThere } from '../access/roles.ts'
import { stillStands } from '../access/still-stands.ts'
import { unlessShut } from '../access/why-shut.ts'
import { tokenOf } from '../artifacts/marks.ts'
import { approval } from '../store/approval.ts'
import { job } from '../store/job.ts'
import { plan } from '../store/plan.ts'
import { request } from '../store/request.ts'
import type { DidBefore } from '../store/sent.ts'
import { sent } from '../store/sent.ts'
import { freshId, printOfContent, type Entered } from '../store/together/transaction.ts'
import type { Answer, Call, Desk, Done, Ready } from './handler.ts'
import { Confirmations } from './confirmations.ts'
import { waitingAgain, waitingFor } from './waiting.ts'

export interface Caller {
  readonly key: string
  readonly connection?: string | undefined
  readonly isOurId?: boolean
  readonly trace?: string | null
}
export type Reply = { readonly [field: string]: unknown }

export const openerFor =
  (desk: Desk, key: string): Opener =>
  (run) =>
    desk.database.as(key, (tx, who) => run(tx, { organisation: who.organisation_id, who }))
const noSession = (): Refusal => refuse('no_session', 'Sign in again. This session has ended')
const requestFor = Effect.fn('requestFor')(function* (
  work: Work,
  writes: boolean,
  { envelope, closes }: Ready,
  before: string | null,
): Effect.fn.Return<{ readonly id: string; readonly number: number } | Refusal, Trouble> {
  if (before !== null) return { id: before, number: (yield* work.tx.one(request.again, { id: before }))?.looks ?? 0 }
  if (envelope.request === undefined) {
    if (envelope.seen !== undefined) return refuse('invalid', '"seen" belongs to a request. Send its "request" as well')
    const id = freshId('q')
    yield* work.tx.tell(request.add, { id })
    return { id, number: 1 }
  }
  const next = yield* work.tx.one(request.next, { id: envelope.request })
  if (next === undefined)
    return refuse('other_request', 'We never gave this "request" to this session. Leave it out to begin a new one')
  if (
    writes &&
    closes !== envelope.request &&
    (yield* work.tx.one(request.open, { id: envelope.request }))?.open !== true
  )
    return refuse(
      'request_closed',
      'This request was taken back, so nothing can be added to it. Leave "request" out to begin a new one',
    )
  return { id: envelope.request, number: next.looks }
})
function mayCall(ready: Ready, kind: string, who: Entered): Refusal | undefined {
  if (kind !== 'reads' && who.only_reads) return refuse('not_allowed', `${who.app_name} was connected for reading only`)
  const id = ready.envelope.changeId
  if (id === undefined) return undefined
  if (id.startsWith(`${who.generation}-`)) return undefined
  return /^g\d+-/.test(id)
    ? refuse('went_back', 'We went back to an earlier state since this was begun. Please look again, and begin anew')
    : refuse('invalid', `Begin your changeId with "${who.generation}-"`)
}

const OurId = Schema.String.check(Schema.isPattern(/^[a-z]{1,2}_[0-9A-Za-z]{22}$/)),
  About = giving({ id: OurId })
type Carrying = (
  desk: Desk,
  caller: Caller,
  name: ActionName,
  raw: unknown,
) => Effect.Effect<Reply | Refusal, WorkTrouble>
export const perform = Effect.fn('perform')(function* (
  desk: Desk,
  caller: Caller,
  name: ActionName,
  raw: unknown,
  carryOut: Carrying = carriedOut,
): Effect.fn.Return<Reply | Refusal, WorkTrouble> {
  const from = performance.now(),
    ended = (outcome: Done['outcome'], reply?: Reply | Refusal): Effect.Effect<void> =>
      Effect.suspend(() => {
        const item =
          (Result.getOrUndefined(readAs(About, reply)) ?? Result.getOrUndefined(readAs(About, raw)))?.id ?? null
        return desk.tellWhatAgentsDo(caller.key, {
          action: name,
          outcome,
          item,
          trace: caller.trace,
          ms: performance.now() - from,
        })
      })
  const reply = yield* Effect.onError(carryOut(desk, caller, name, raw), () =>
    ended(desk.handlers[name].kind === 'reads' ? 'failed' : 'unconfirmed'),
  )
  yield* ended(isRefusal(reply) ? 'refused' : 'ok', reply)
  return reply
})
const carriedOut = Effect.fn('carriedOut')(function* (
  desk: Desk,
  caller: Caller,
  name: ActionName,
  raw: unknown,
): Effect.fn.Return<Reply | Refusal, WorkTrouble> {
  const { kind, read } = desk.handlers[name],
    ready = read(raw)
  if (isRefusal(ready)) return ready
  const { right } = desk.keeper.world,
    arrival = right.arrival()
  const open = openerFor(desk, caller.key),
    print = printOfContent({ name, wish: ready.wish })
  const within = (carryOut: (work: Work, call: Call) => Effect.Effect<Answer | Refusal, Trouble>) =>
    desk.keeper.work(
      open,
      ready.wants(desk.keeper.isOpenFor(desk.database.holderOf(caller.key)?.person)),
      (work): Effect.Effect<Reply | Refusal, Trouble> =>
        Effect.gen(function* () {
          const { who } = work.asking
          if (who === undefined) return noSession()
          const no = mayCall(ready, kind, who)
          if (no !== undefined) return no
          const changeId = ready.envelope.changeId ?? '',
            before = kind === 'reads' ? undefined : yield* work.tx.one(sent.one, { app: who.app, changeId })
          const its = yield* requestFor(
            work,
            kind !== 'reads' && before === undefined,
            ready,
            before?.request_id ?? null,
          )
          if (isRefusal(its)) return its
          const seen = ready.envelope.seen ?? [],
            numbers = desk.looks.numbers(
              its.id,
              its.id === before?.request_id && its.id !== ready.envelope.request ? [] : seen,
            )
          if (isRefusal(numbers)) return numbers
          const call: Call = {
            desk,
            who,
            request: its.id,
            number: its.number,
            seen,
            changeId,
            connection:
              caller.connection?.startsWith(`${who.session_id}:`) === true ? caller.connection : who.session_id,
            via: who.kind === 'web' ? 'web' : 'agent',
            approved: undefined,
            confirmations: new Confirmations(),
          }
          if (before !== undefined && before.print !== print)
            return refuse('invalid', 'This changeId was used for something else already')
          const ended =
            before === undefined && changesFiles(name, ready.input) ? right.refusal(arrival, who) : undefined
          if (ended !== undefined) return ended
          const counts = before === undefined && who.kind !== 'web' && who.plan !== null,
            countWork = (more: number): Effect.Effect<void, Trouble> =>
              Effect.gen(function* () {
                if (counts) yield* work.tx.tell(plan.countAgentWork, { more, allTrials: desk.agentWorkOfAllTrials })
              })
          yield* countWork(0)
          const answer =
            before === undefined ? yield* carryOut(work, call) : yield* repeat(work, call, name, ready, before.did)
          if (isRefusal(answer)) return answer
          if (kind !== 'reads' && before === undefined)
            yield* work.tx.tell(sent.add, {
              app: who.app,
              changeId,
              request: its.id,
              print,
              did: JSON.stringify(answer.did ?? { rests: [] }),
            })
          yield* desk.looks.keep(work, its.id, its.number, numbers, answer.marks ?? [])
          if (answer.isOnlyALook !== true) yield* countWork(1)
          const reply = {
              ...answer.body,
              request: its.id,
              seen: tokenOf(its.id, its.number),
              generation: who.generation,
            },
            problems = desk.problems(name, reply)
          if (problems.length > 0)
            return yield* Effect.die(new Error(`Our own reply breaks the contract: ${problems.slice(0, 5).join('. ')}`))
          return reply
        }),
    )
  const shown = Effect.fn('shown')(function* (needs: NeedsPerson): Effect.fn.Return<Reply | Refusal, WorkTrouble> {
    const { based } = needs,
      isOurId = caller.isOurId === true,
      before =
        ready.envelope.changeId === undefined || isOurId
          ? yield* desk.database.as(caller.key, (tx) => tx.one(approval.same, { action: name, print, based }))
          : undefined
    if (before?.state === 'waiting')
      return yield* within((_work, call) =>
        Effect.succeed({
          body: waitingFor(call, before.id, name, ready.input),
          did: { approval: before.id, rests: [] },
        }),
      )
    if (before?.state === 'approved' && !isOurId)
      return yield* within((work, call) => ready.run(work, { ...call, approved: { id: before.id, based } }))
    return yield* within((work, call) => ask(work, call, name, ready.input, print, needs, undefined))
  })
  return yield* unlessShut(() =>
    Effect.gen(function* () {
      const { closes } = ready,
        no = yield* ready.before(desk, caller.key)
      if (no !== undefined) return no
      if (closes !== undefined)
        yield* desk.database.as(caller.key, (tx, who) =>
          Effect.gen(function* () {
            if ((mayCall(ready, kind, who) ?? right.refusal(arrival, who)) === undefined)
              yield* tx.tell(request.close, { id: closes })
          }),
        )
      return yield* within((work, call) => ready.run(work, call)).pipe(
        Effect.catchTags({
          NeedsPerson: (needs) => shown(needs),
          NeedsDraft: ({ refusal }) =>
            within((work, call) => ready.asDraft(work, call, refusal)).pipe(
              Effect.catchTag('NeedsPerson', (needs) =>
                within((work, call) => ask(work, call, name, ready.input, print, needs, refusal)),
              ),
            ),
        }),
      )
    }),
  )
})
const repeat = Effect.fn('repeat')(function* (
  work: Work,
  call: Call,
  name: ActionName,
  ready: Ready,
  before: DidBefore,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const { approval: waits } = before,
    again = (did: DidBefore): Effect.Effect<Answer | Refusal, Trouble> =>
      Effect.gen(function* () {
        const { rests } = did
        return rests === undefined
          ? refuse('invalid', 'This was done already')
          : (yield* stillStands(work.tx, rests))
            ? yield* ready.again(work, call, { ...did, rests })
            : notThere()
      })
  return yield* typeof waits === 'string' ? waitingAgain(work, call, waits, name, ready.input, again) : again(before)
})
const ask = Effect.fn('ask')(function* (
  work: Work,
  call: Call,
  name: ActionName,
  input: unknown,
  print: string,
  needs: NeedsPerson,
  instead: Refusal | undefined,
): Effect.fn.Return<Answer, Trouble> {
  const id = freshId('p')
  yield* work.tx.tell(approval.add, {
    id,
    request: call.request,
    action: name,
    asked: JSON.stringify(input),
    print,
    shows: JSON.stringify(needs.shows),
    based: needs.based,
    instead: instead === undefined ? null : JSON.stringify(instead),
    rests: JSON.stringify(needs.rests),
  })
  return { body: waitingFor(call, id, name, input), did: { approval: id, rests: [] } }
})
export const careFor = (
  work: Work,
  what: 'refresh links' | 'refresh search' | 'save a snapshot',
  about: string,
): Effect.Effect<number, DatabaseTrouble> => work.tx.tell(job.care, { id: freshId('j'), what, about, seconds: 0 })
export const whoCalls = (desk: Desk, caller: Caller): Effect.Effect<Entered | Refusal, DatabaseTrouble> =>
  unlessShut(() => desk.database.as(caller.key, (_tx, who) => Effect.succeed(who)))
