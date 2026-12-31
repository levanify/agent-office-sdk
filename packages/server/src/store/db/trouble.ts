import { Cause, Effect, Schema } from 'effect'

export class DatabaseError extends Schema.TaggedError<DatabaseError>()('DatabaseError', {
  message: Schema.String,
  code: Schema.String,
  constraint: Schema.optional(Schema.String),
  cause: Schema.optional(Schema.Defect()),
}) {}
export class DoorShut extends Schema.TaggedError<DoorShut>()('DoorShut', {
  message: Schema.String,
  reason: Schema.String,
  names: Schema.String,
}) {}
export class CommitUnknown extends Schema.TaggedError<CommitUnknown>()('CommitUnknown', {
  message: Schema.String,
  cause: Schema.Defect(),
}) {}
export class NotConnected extends Schema.TaggedError<NotConnected>()('NotConnected', {
  message: Schema.String,
  cause: Schema.Defect(),
}) {}
export class BucketRefused extends Schema.TaggedError<BucketRefused>()('BucketRefused', {
  message: Schema.String,
  status: Schema.Finite,
  cause: Schema.optional(Schema.Defect()),
}) {}
export const mayPass = ({ status }: BucketRefused): boolean => status === 408 || status === 429 || status >= 500
export type DatabaseTrouble = DatabaseError | DoorShut | CommitUnknown | NotConnected | BucketRefused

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
    Effect.catchCause(work, (cause) =>
      Effect.sync(() => {
        if (!Cause.hasInterruptsOnly(cause)) report(Cause.squash(cause))
        return undefined
      }),
    )
