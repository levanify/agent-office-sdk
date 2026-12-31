import { Result, Schema } from 'effect'
import { giving, readAs, isRefusal, refuse, type ActionName, type Refusal } from '@office/core'
import { NeedsDraft, NeedsPerson, type Opener, type Work } from '../artifacts/keeper.ts'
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
async function requestFor(
  work: Work,
  writes: boolean,
  { envelope, closes }: Ready,
  before: string | null,
): Promise<{ readonly id: string; readonly number: number } | Refusal> {
  if (before !== null) return { id: before, number: (await work.tx.one(request.again, { id: before }))?.looks ?? 0 }
  if (envelope.request === undefined) {
    if (envelope.seen !== undefined) return refuse('invalid', '"seen" belongs to a request. Send its "request" as well')
    const id = freshId('q')
    await work.tx.tell(request.add, { id })
    return { id, number: 1 }
  }
  const next = await work.tx.one(request.next, { id: envelope.request })
  if (next === undefined)
    return refuse('other_request', 'We never gave this "request" to this session. Leave it out to begin a new one')
  if (
    writes &&
    closes !== envelope.request &&
    (await work.tx.one(request.open, { id: envelope.request }))?.open !== true
  )
    return refuse(
      'request_closed',
      'This request was taken back, so nothing can be added to it. Leave "request" out to begin a new one',
    )
  return { id: envelope.request, number: next.looks }
}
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
export async function perform(
  desk: Desk,
  caller: Caller,
  name: ActionName,
  raw: unknown,
  carryOut = carriedOut,
): Promise<Reply | Refusal> {
  const from = performance.now(),
    ended = async (outcome: Done['outcome'], reply?: Reply | Refusal): Promise<void> => {
      const item =
        (Result.getOrUndefined(readAs(About, reply)) ?? Result.getOrUndefined(readAs(About, raw)))?.id ?? null
      await desk.tellWhatAgentsDo(caller.key, {
        action: name,
        outcome,
        item,
        trace: caller.trace,
        ms: performance.now() - from,
      })
    }
  try {
    const reply = await carryOut(desk, caller, name, raw)
    await ended(isRefusal(reply) ? 'refused' : 'ok', reply)
    return reply
  } catch (error) {
    await ended(desk.handlers[name].kind === 'reads' ? 'failed' : 'unconfirmed')
    throw error
  }
}
async function carriedOut(desk: Desk, caller: Caller, name: ActionName, raw: unknown): Promise<Reply | Refusal> {
  const { kind, read } = desk.handlers[name],
    ready = read(raw)
  if (isRefusal(ready)) return ready
  const { right } = desk.keeper.world,
    arrival = right.arrival()
  const open = openerFor(desk, caller.key),
    print = printOfContent({ name, wish: ready.wish })
  const within = (carryOut: (work: Work, call: Call) => Promise<Answer | Refusal>) =>
    desk.keeper.work(
      open,
      ready.wants(desk.keeper.isOpenFor(desk.database.holderOf(caller.key)?.person)),
      async (work): Promise<Reply | Refusal> => {
        const { who } = work.asking
        if (who === undefined) return noSession()
        const no = mayCall(ready, kind, who)
        if (no !== undefined) return no
        const changeId = ready.envelope.changeId ?? '',
          before = kind === 'reads' ? undefined : await work.tx.one(sent.one, { app: who.app, changeId })
        const its = await requestFor(work, kind !== 'reads' && before === undefined, ready, before?.request_id ?? null)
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
          connection: caller.connection?.startsWith(`${who.session_id}:`) === true ? caller.connection : who.session_id,
          via: who.kind === 'web' ? 'web' : 'agent',
          approved: undefined,
          confirmations: new Confirmations(),
        }
        if (before !== undefined && before.print !== print)
          return refuse('invalid', 'This changeId was used for something else already')
        const ended = before === undefined && changesFiles(name, ready.input) ? right.refusal(arrival, who) : undefined
        if (ended !== undefined) return ended
        const counts = before === undefined && who.kind !== 'web' && who.plan !== null,
          countWork = async (more: number): Promise<void> => {
            if (counts) await work.tx.tell(plan.countAgentWork, { more, allTrials: desk.agentWorkOfAllTrials })
          }
        await countWork(0)
        const answer =
          before === undefined ? await carryOut(work, call) : await repeat(work, call, name, ready, before.did)
        if (isRefusal(answer)) return answer
        if (kind !== 'reads' && before === undefined)
          await work.tx.tell(sent.add, {
            app: who.app,
            changeId,
            request: its.id,
            print,
            did: JSON.stringify(answer.did ?? { rests: [] }),
          })
        await desk.looks.keep(work, its.id, its.number, numbers, answer.marks ?? [])
        if (answer.isOnlyALook !== true) await countWork(1)
        const reply = {
            ...answer.body,
            request: its.id,
            seen: tokenOf(its.id, its.number),
            generation: who.generation,
          },
          problems = desk.problems(name, reply)
        if (problems.length > 0)
          throw new Error(`Our own reply breaks the contract: ${problems.slice(0, 5).join('. ')}`)
        return reply
      },
    )
  return unlessShut(async () => {
    const { closes } = ready,
      no = await ready.before(desk, caller.key)
    if (no !== undefined) return no
    if (closes !== undefined)
      await desk.database.as(caller.key, async (tx, who) => {
        if ((mayCall(ready, kind, who) ?? right.refusal(arrival, who)) === undefined)
          await tx.tell(request.close, { id: closes })
      })
    try {
      return await within((work, call) => ready.run(work, call))
    } catch (error) {
      if (error instanceof NeedsPerson) {
        const { based } = error,
          isOurId = caller.isOurId === true,
          before =
            ready.envelope.changeId === undefined || isOurId
              ? await desk.database.as(caller.key, (tx) => tx.one(approval.same, { action: name, print, based }))
              : undefined
        if (before?.state === 'waiting')
          return within((_work, call) =>
            Promise.resolve({
              body: waitingFor(call, before.id, name, ready.input),
              did: { approval: before.id, rests: [] },
            }),
          )
        if (before?.state === 'approved' && !isOurId)
          return within((work, call) => ready.run(work, { ...call, approved: { id: before.id, based } }))
        return within((work, call) => ask(work, call, name, ready.input, print, error, undefined))
      }
      if (!(error instanceof NeedsDraft)) throw error
      const { refusal } = error
      try {
        return await within((work, call) => ready.asDraft(work, call, refusal))
      } catch (again) {
        if (again instanceof NeedsPerson)
          return within((work, call) => ask(work, call, name, ready.input, print, again, refusal))
        throw again
      }
    }
  })
}
async function repeat(
  work: Work,
  call: Call,
  name: ActionName,
  ready: Ready,
  before: DidBefore,
): Promise<Answer | Refusal> {
  const { approval: waits } = before,
    again = async (did: DidBefore): Promise<Answer | Refusal> => {
      const { rests } = did
      return rests === undefined
        ? refuse('invalid', 'This was done already')
        : (await stillStands(work.tx, rests))
          ? ready.again(work, call, { ...did, rests })
          : notThere()
    }
  return typeof waits === 'string' ? waitingAgain(work, call, waits, name, ready.input, again) : again(before)
}
async function ask(
  work: Work,
  call: Call,
  name: ActionName,
  input: unknown,
  print: string,
  needs: NeedsPerson,
  instead: Refusal | undefined,
): Promise<Answer> {
  const id = freshId('p')
  await work.tx.tell(approval.add, {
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
}
export const careFor = (
  work: Work,
  what: 'refresh links' | 'refresh search' | 'save a snapshot',
  about: string,
): Promise<number> => work.tx.tell(job.care, { id: freshId('j'), what, about, seconds: 0 })
export const whoCalls = (desk: Desk, caller: Caller): Promise<Entered | Refusal> =>
  unlessShut<Entered | Refusal>(() => desk.database.as(caller.key, (_tx, who) => Promise.resolve(who)))
