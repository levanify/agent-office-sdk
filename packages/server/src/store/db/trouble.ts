import { Cause, Effect, Schema } from 'effect'

export class DatabaseError extends Schema.TaggedError<DatabaseError, { readonly brand: unique symbol }>()(
  'DatabaseError',
  {
    message: Schema.String,
    code: Schema.String,
    constraint: Schema.optional(Schema.String),
    cause: Schema.optional(Schema.Defect()),
  },
) {}
export class DoorShut extends Schema.TaggedError<DoorShut, { readonly brand: unique symbol }>()('DoorShut', {
  message: Schema.String,
  reason: Schema.String,
  names: Schema.String,
}) {}
export class CommitUnknown extends Schema.TaggedError<CommitUnknown, { readonly brand: unique symbol }>()(
  'CommitUnknown',
  {
    message: Schema.String,
    cause: Schema.Defect(),
  },
) {}
export class NotConnected extends Schema.TaggedError<NotConnected, { readonly brand: unique symbol }>()(
  'NotConnected',
  {
    message: Schema.String,
    cause: Schema.Defect(),
  },
) {}
export class BucketRefused extends Schema.TaggedError<BucketRefused, { readonly brand: unique symbol }>()(
  'BucketRefused',
  {
    message: Schema.String,
    status: Schema.Finite,
    cause: Schema.optional(Schema.Defect()),
  },
) {}
export class DiskRefused extends Schema.TaggedError<DiskRefused, { readonly brand: unique symbol }>()('DiskRefused', {
  message: Schema.String,
  code: Schema.String,
  cause: Schema.Defect(),
}) {}
export const mayPass = ({ status }: BucketRefused): boolean => status === 408 || status === 429 || status >= 500
export type DatabaseTrouble = DatabaseError | DoorShut | CommitUnknown | NotConnected | BucketRefused | DiskRefused

const Coded = Schema.Struct({ code: Schema.String })
export const codeOf = (error: unknown): string => (Schema.is(Coded)(error) ? error.code : '')
export const wordsOf = (error: unknown): string => (error instanceof Error ? error.message : String(error))
export const diskRefused = (cause: unknown): DiskRefused =>
  new DiskRefused({ message: wordsOf(cause), code: codeOf(cause), cause })
export const onDisk = <T>(ask: () => PromiseLike<T>): Effect.Effect<T, DiskRefused> =>
  Effect.tryPromise({ try: ask, catch: diskRefused })
const isDiskRefused = Schema.is(DiskRefused)
export const asItCame = <T, E, R>(
  work: Effect.Effect<T, E | DiskRefused, R>,
): Effect.Effect<T, Exclude<E, DiskRefused>, R> => {
  const itself = Effect.catchIf(work, isDiskRefused, ({ cause }) => Effect.die(cause))
  return itself
}

export const doorShut = (said: string): DoorShut => {
  const [reason = said, ...names] = said.split(':')
  return new DoorShut({ message: said, reason, names: names.join(':') })
}
export const isClash = (error: unknown): boolean =>
  error instanceof DatabaseError && ['40P01', '40001', '23505'].includes(error.code)

export type Report = (error: unknown) => void
export const reporting =
  (report: Report) =>
  <T, E, R>(work: Effect.Effect<T, E, R>): Effect.Effect<T | undefined, never, R> =>
    Effect.matchCause(work, {
      onSuccess: (done): T | undefined => done,
      onFailure: (cause) => {
        if (!Cause.hasInterruptsOnly(cause)) report(Cause.squash(cause))
        return undefined
      },
    })
