import { isRefusal, refuse, type ActionName, type Refusal } from '@office/core'
import { NeedsDraft, NeedsPerson, type Opener, type Work } from '../artifacts/keeper.ts'
import { changesFiles } from '../access/licence-rule.ts'
import { tokenOf } from '../artifacts/marks.ts'
import { approval } from '../store/approval.ts'
import { job } from '../store/job.ts'
import { request } from '../store/request.ts'
import { sent } from '../store/sent.ts'
import { DoorShut, freshId, printOfContent, type Entered } from '../store/together/transaction.ts'
import type { Answer, Call, Desk, Did, Envelope, Ready } from './handler.ts'
import { waitingAgain } from './waiting.ts'

export interface Caller { readonly key: string; readonly connection?: string; readonly door?: string }
export type Reply = { readonly [field: string]: unknown }

export const openerFor = (desk: Desk, key: string): Opener => (run) => desk.database.as(key, (tx, who) => run(tx, { organisation: who.organisation_id, who }))
const noSession = (): Refusal => refuse('no_session', 'Sign in again. This session has ended')
export async function unlessShut<T>(go: () => Promise<T>): Promise<T | Refusal> {
  try { return await go() } catch (error) {
    if (error instanceof DoorShut && error.reason === 'no_session') return noSession()
    throw error
  }
}
async function requestFor(work: Work, writes: boolean, envelope: Envelope): Promise<{ readonly id: string; readonly number: number } | Refusal> {
  if (envelope.request === undefined) {
    if (envelope.seen !== undefined) return refuse('invalid', '"seen" belongs to a request. Send its "request" as well')
    const id = freshId('q')
    await work.tx.tell(request.add, { id })
    return { id, number: 1 }
  }
  const next = await work.tx.one(request.next, { id: envelope.request })
  if (next === undefined) return refuse('invalid', 'We never gave this "request" to this session. Leave it out to begin a new one')
  if (writes && (await work.tx.one(request.open, { id: envelope.request }))?.open !== true) return refuse('request_closed', 'This request was taken back, so nothing can be added to it. Leave "request" out to begin a new one')
  return { id: envelope.request, number: next.looks }
}
function mayCall(ready: Ready, kind: string, who: Entered, door: string): Refusal | undefined {
  if (who.resource !== '' && who.resource !== door) return refuse('not_allowed', 'This key was made for another address')
  if (kind !== 'reads' && who.only_reads) return refuse('not_allowed', `${who.app_name} was connected for reading only`)
  if (kind === 'person_only' && who.kind !== 'web') return refuse('not_allowed', 'Only a person can do this, on our own page')
  const id = ready.envelope.changeId
  if (id === undefined) return undefined
  if (id.startsWith(`${who.generation}-`)) return undefined
  return /^g\d+-/.test(id) ? refuse('went_back', 'We went back to an earlier state since this was begun. Please look again, and begin anew') : refuse('invalid', `Begin your changeId with "${who.generation}-"`)
}

export async function perform(desk: Desk, caller: Caller, name: ActionName, raw: unknown): Promise<Reply | Refusal> {
  const { kind, read } = desk.handlers[name], ready = read(raw)
  if (isRefusal(ready)) return ready
  const ended = changesFiles(name, ready.input) ? desk.keeper.world.licence?.refusal() : undefined
  const open = openerFor(desk, caller.key), print = printOfContent({ name, input: ready.input })
  const within = (carryOut: (work: Work, call: Call) => Promise<Answer | Refusal>) => desk.keeper.work(open, ready.wants(desk.keeper.isOpen), async (work): Promise<Reply | Refusal> => {
    const { who } = work.asking
    if (who === undefined) return noSession()
    const no = mayCall(ready, kind, who, caller.door ?? '')
    if (no !== undefined) return no
    const changeId = ready.envelope.changeId ?? '', before = kind === 'reads' ? undefined : await work.tx.one(sent.one, { app: who.app, changeId })
    const its = await requestFor(work, kind !== 'reads' && before === undefined, ready.envelope)
    if (isRefusal(its)) return its
    const seen = ready.envelope.seen ?? [], numbers = desk.looks.numbers(its.id, seen)
    if (isRefusal(numbers)) return numbers
    const call: Call = { desk, who, request: its.id, number: its.number, seen, changeId, connection: caller.connection ?? who.session_id, via: who.kind === 'web' ? 'web' : 'agent', approved: undefined }
    if (before !== undefined && before.print !== print) return refuse('invalid', 'This changeId was used for something else already')
    if (before === undefined && ended !== undefined) return ended
    const answer = before === undefined ? await carryOut(work, call) : await repeat(work, call, ready, before.did)
    if (isRefusal(answer)) return answer
    if (kind !== 'reads' && before === undefined) await work.tx.tell(sent.add, { app: who.app, changeId, print, did: JSON.stringify(answer.did ?? {}) })
    await desk.looks.keep(work, its.id, its.number, numbers, answer.marks ?? [])
    const reply = { ...answer.body, request: its.id, seen: tokenOf(its.id, its.number), generation: who.generation }, problems = desk.problems(name, reply)
    if (problems.length > 0) throw new Error(`Our own reply breaks the contract: ${problems.slice(0, 5).join('. ')}`)
    return reply
  })
  return unlessShut(async () => {
    try { return await within((work, call) => ready.run(work, call)) } catch (error) {
      if (error instanceof NeedsDraft) return within((work, call) => ready.asDraft(work, call, error.refusal))
      if (!(error instanceof NeedsPerson)) throw error
      return within((work, call) => ask(work, call, name, ready.input, print, error))
    }
  })
}
async function repeat(work: Work, call: Call, ready: Ready, did: Did): Promise<Answer | Refusal> {
  const { approval: waits } = did
  return typeof waits === 'string' ? waitingAgain(work, call, waits, (did2) => ready.again(work, call, did2)) : ready.again(work, call, did)
}
async function ask(work: Work, call: Call, name: ActionName, input: unknown, print: string, needs: NeedsPerson): Promise<Answer> {
  const id = freshId('p')
  await work.tx.tell(approval.add, { id, request: call.request, action: name, asked: JSON.stringify(input), print, shows: JSON.stringify(needs.shows), based: needs.based })
  return { body: { status: 'waiting_for_approval', approvalUrl: `${call.desk.origin}/approve/${id}`, ...blanks(name, input) }, did: { approval: id } }
}
const blanks = (name: ActionName, input: unknown): Reply => {
  if (name === 'edit') return { moved: 0, changes: [], alsoChanged: [], errors: [] }
  if (name === 'create') { const given = typeof input === 'object' && input !== null ? { ...input } : {}; return { type: 'type' in given ? given.type : 'document', in: 'in' in given ? given.in : 'My files', existed: false } }
  return {}
}
export const careFor = (work: Work, what: 'refresh links' | 'refresh search' | 'save a snapshot', about: string): Promise<number> => work.tx.tell(job.care, { id: freshId('j'), what, about, seconds: 0 })
export const whoCalls = (desk: Desk, caller: Caller): Promise<Entered | Refusal> => unlessShut<Entered | Refusal>(() => desk.database.as(caller.key, (_tx, who) => Promise.resolve(who.resource === '' || who.resource === caller.door ? who : noSession())))
