import type { DatabaseTrouble } from '../store/db/trouble.ts'
import type { Trouble, WorkTrouble } from '../artifacts/trouble.ts'
import type { People } from '@agent-access/client'
import {
  byDefault,
  fieldNames,
  giving,
  isRefusal,
  issuesIn,
  readAs,
  refuse,
  type Action,
  type ActionName,
  type ActionKind,
  type ActionParts,
  type Fields,
  type Refusal,
  type Unread,
} from '@office/core'
import { Effect, Result, Schema } from 'effect'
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
  readonly tellWhatAgentsDo: (key: string, done: Done) => Effect.Effect<void>
  readonly meet: (key: string, called: string) => Effect.Effect<true | Refusal, DatabaseTrouble>
  readonly hearWhoIsThere: (key: string) => Effect.Effect<void, DatabaseTrouble>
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
const Before = Schema.Struct({ body: giving({}), marks: byDefault(Marks, []) })
export function doneBefore(did: DidBefore): Answer | Refusal {
  const its = readAs(Before, did)
  return Result.isSuccess(its) ? its.success : refuse('invalid', 'This was done already')
}
export interface Handler<Input> {
  readonly closes?: (input: Input) => string | undefined
  readonly before?: (desk: Desk, key: string, input: Input) => Effect.Effect<Refusal | undefined, WorkTrouble>
  readonly wants?: (input: Input, isOpen: IsOpen) => readonly Wanted[]
  readonly run: (work: Work, call: Call, input: Input) => Effect.Effect<Answer | Refusal, Trouble>
  readonly byAgent?: (work: Work, call: Call, input: Input) => Effect.Effect<Answer | Refusal, Trouble>
  readonly asDraft?: (work: Work, call: Call, input: Input, why: Refusal) => Effect.Effect<Answer | Refusal, Trouble>
  readonly again?: (work: Work, call: Call, input: Input, did: Did) => Effect.Effect<Answer | Refusal, Trouble>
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
  readonly before: (desk: Desk, key: string) => Effect.Effect<Refusal | undefined, WorkTrouble>
  readonly wants: (isOpen: IsOpen) => readonly Wanted[]
  readonly run: (work: Work, call: Call) => Effect.Effect<Answer | Refusal, Trouble>
  readonly asDraft: (work: Work, call: Call, why: Refusal) => Effect.Effect<Answer | Refusal, Trouble>
  readonly again: (work: Work, call: Call, did: Did) => Effect.Effect<Answer | Refusal, Trouble>
}

export function explain(error: Unread, known: readonly string[]): string {
  return issuesIn(error)
    .slice(0, 5)
    .map((issue) => {
      const at = issue.path.join('.')
      if (issue.unknown !== undefined)
        return issue.unknown
          .map((k) => {
            const near = issue.path.length === 0 ? closest(k, known) : undefined
            return `${at === '' ? '' : `${at}: `}"${k}" is not known${near === undefined ? '' : `. Did you mean "${near}"?`}`
          })
          .join('. ')
      return `${at === '' ? 'The input' : at}: ${issue.message}`
    })
    .join('. ')
}
const Enveloped = giving({
  changeId: Schema.optional(Schema.String),
  request: Schema.optional(Schema.String),
  seen: Schema.optional(Schema.Array(Schema.String)),
  baseRevision: Schema.optional(Schema.Unknown),
  reliedOn: Schema.optional(Schema.Unknown),
})
const confirmed = Effect.fn('confirmed')(function* (
  work: Work,
  call: Call,
  run: (call: Call) => Effect.Effect<Answer | Refusal, Trouble>,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const confirmations = new Confirmations(),
    answer = yield* run({ ...call, confirmations })
  if (!isRefusal(answer)) yield* confirmations.settle(call.approved?.based, work.covered)
  return answer
})
const onlyAPerson = (): Refusal => refuse('not_allowed', 'Only a person can do this, on our own page')
export function carry<K extends ActionKind, I extends Fields, O extends Fields>(
  action: Action<K, I, O> & ActionParts<I, O>,
  handler: Handler<NoInfer<I['Type']>>,
): Carried {
  const run = (work: Work, call: Call, input: I['Type']): Effect.Effect<Answer | Refusal, Trouble> =>
    action.kind === 'person_only' && call.who.kind !== 'web'
      ? (handler.byAgent?.(work, call, input) ?? Effect.succeed(onlyAPerson()))
      : handler.run(work, call, input)
  return {
    kind: action.kind,
    read: (raw) => {
      const read = readAs(action.input, raw)
      if (Result.isFailure(read)) return refuse('invalid', explain(read.failure, fieldNames(action.input)))
      const input = read.success,
        { changeId, request, seen, baseRevision: _, reliedOn: __, ...wish } = Schema.decodeUnknownSync(Enveloped)(input)
      return {
        envelope: { changeId, request, seen },
        input,
        wish,
        closes: handler.closes?.(input),
        before: (desk, key) => handler.before?.(desk, key, input) ?? Effect.undefined,
        wants: (isOpen) => handler.wants?.(input, isOpen) ?? [],
        run: (work, call) => confirmed(work, call, (its) => run(work, its, input)),
        asDraft: (work, call, why) =>
          confirmed(work, call, (its) => handler.asDraft?.(work, its, input, why) ?? Effect.succeed(why)),
        again: (work, call, did) => handler.again?.(work, call, input, did) ?? Effect.succeed(doneBefore(did)),
      }
    },
  }
}
