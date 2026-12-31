import type { People } from '@agent-access/client'
import {
  isRefusal,
  refuse,
  type Action,
  type ActionName,
  type ActionKind,
  type ActionParts,
  type Refusal,
} from '@office/core'
import { z } from 'zod'
import type { Looks } from '../artifacts/marks.ts'
import type { IsOpen, Keeper, Wanted, Work } from '../artifacts/keeper.ts'
import { Marks } from '../store/look.ts'
import type { DidBefore, RestsOn } from '../store/sent.ts'
import type { Database, Entered } from '../store/together/transaction.ts'
import { closest } from './closest.ts'
import { Confirmations } from './confirmations.ts'

export type Handlers = Readonly<Record<ActionName, Carried>>
export type Done = Parameters<People['record']>[1]
export interface Desk {
  readonly handlers: Handlers
  readonly problems: (name: ActionName, reply: unknown) => readonly string[]
  readonly database: Database
  readonly keeper: Keeper
  readonly looks: Looks
  readonly origin: string
  readonly agentWorkOfAllTrials: number | null
  readonly accessChanged: (organisation: string) => void
  readonly folderChanged: (organisation: string, workspace: string) => void
  readonly wake: () => void
  readonly tellWhatAgentsDo: (key: string, done: Done) => Promise<void>
  readonly meet: (key: string, called: string) => Promise<true | Refusal>
  readonly hearWhoIsThere: (key: string) => Promise<undefined>
}
export interface Call {
  readonly desk: Desk
  readonly who: Entered
  readonly request: string
  readonly number: number
  readonly seen: readonly string[]
  readonly changeId: string
  readonly connection: string
  readonly via: 'web' | 'agent'
  readonly approved: { readonly id: string; readonly based: string } | undefined
  readonly confirmations: Confirmations
}
export type Did = { readonly rests: RestsOn; readonly [name: string]: unknown }
export interface Answer {
  readonly body: { readonly [field: string]: unknown }
  readonly marks?: Marks
  readonly did?: Did
  readonly isOnlyALook?: true
}
export const answered = (body: Answer['body'], rests: RestsOn): Answer => ({ body, did: { body, rests } })
const Before = z.object({ body: z.looseObject({}).readonly(), marks: Marks.default([]) })
export function doneBefore(did: DidBefore): Answer | Refusal {
  const its = Before.safeParse(did)
  return its.success ? its.data : refuse('invalid', 'This was done already')
}
export interface Handler<Input> {
  readonly closes?: (input: Input) => string | undefined
  readonly before?: (desk: Desk, key: string, input: Input) => Promise<Refusal | undefined>
  readonly wants?: (input: Input, isOpen: IsOpen) => readonly Wanted[]
  readonly run: (work: Work, call: Call, input: Input) => Promise<Answer | Refusal>
  readonly byAgent?: (work: Work, call: Call, input: Input) => Promise<Answer | Refusal>
  readonly asDraft?: (work: Work, call: Call, input: Input, why: Refusal) => Promise<Answer | Refusal>
  readonly again?: (work: Work, call: Call, input: Input, did: Did) => Promise<Answer | Refusal>
}
export interface Envelope {
  readonly changeId: string | undefined
  readonly request: string | undefined
  readonly seen: readonly string[] | undefined
}
export interface Carried {
  readonly kind: ActionKind
  readonly read: (raw: unknown) => Ready | Refusal
}
export interface Ready {
  readonly envelope: Envelope
  readonly wish: unknown
  readonly input: unknown
  readonly closes: string | undefined
  readonly before: (desk: Desk, key: string) => Promise<Refusal | undefined>
  readonly wants: (isOpen: IsOpen) => readonly Wanted[]
  readonly run: (work: Work, call: Call) => Promise<Answer | Refusal>
  readonly asDraft: (work: Work, call: Call, why: Refusal) => Promise<Answer | Refusal>
  readonly again: (work: Work, call: Call, did: Did) => Promise<Answer | Refusal>
}

export function explain(error: z.ZodError, known: readonly string[]): string {
  return error.issues
    .slice(0, 5)
    .map((issue) => {
      const at = issue.path.join('.')
      if (issue.code === 'unrecognized_keys')
        return issue.keys
          .map((k) => {
            const near = issue.path.length === 0 ? closest(k, known) : undefined
            return `${at === '' ? '' : `${at}: `}"${k}" is not known${near === undefined ? '' : `. Did you mean "${near}"?`}`
          })
          .join('. ')
      return `${at === '' ? 'The input' : at}: ${issue.message}`
    })
    .join('. ')
}
const Enveloped = z.looseObject({
  changeId: z.string().optional(),
  request: z.string().optional(),
  seen: z.array(z.string()).optional(),
  baseRevision: z.unknown().optional(),
  reliedOn: z.unknown().optional(),
})
async function confirmed(
  work: Work,
  call: Call,
  run: (call: Call) => Promise<Answer | Refusal>,
): Promise<Answer | Refusal> {
  const confirmations = new Confirmations(),
    answer = await run({ ...call, confirmations })
  if (!isRefusal(answer)) confirmations.settle(call.approved?.based, work.covered)
  return answer
}
const onlyAPerson = (): Refusal => refuse('not_allowed', 'Only a person can do this, on our own page')
export function carry<K extends ActionKind, I extends z.ZodObject, O extends z.ZodObject>(
  action: Action<K, I, O> & ActionParts<I, O>,
  handler: Handler<NoInfer<z.output<I>>>,
): Carried {
  const run = async (work: Work, call: Call, input: z.output<I>): Promise<Answer | Refusal> =>
    action.kind === 'person_only' && call.who.kind !== 'web'
      ? (handler.byAgent?.(work, call, input) ?? onlyAPerson())
      : handler.run(work, call, input)
  return {
    kind: action.kind,
    read: (raw) => {
      const read = action.input.safeParse(raw)
      if (!read.success) return refuse('invalid', explain(read.error, Object.keys(action.input.shape)))
      const input = read.data,
        { changeId, request, seen, baseRevision: _, reliedOn: __, ...wish } = Enveloped.parse(input)
      return {
        envelope: { changeId, request, seen },
        input,
        wish,
        closes: handler.closes?.(input),
        before: (desk, key) => handler.before?.(desk, key, input) ?? Promise.resolve(undefined),
        wants: (isOpen) => handler.wants?.(input, isOpen) ?? [],
        run: (work, call) => confirmed(work, call, (its) => run(work, its, input)),
        asDraft: (work, call, why) =>
          confirmed(work, call, (its) => handler.asDraft?.(work, its, input, why) ?? Promise.resolve(why)),
        again: (work, call, did) => handler.again?.(work, call, input, did) ?? Promise.resolve(doneBefore(did)),
      }
    },
  }
}
