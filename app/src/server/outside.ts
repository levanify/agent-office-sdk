import { Effect, Schema } from 'effect'
import { DiskRefused } from '@office/server/effect'

export class OutsideFailed extends Schema.TaggedError<OutsideFailed, { readonly brand: unique symbol }>()(
  'OutsideFailed',
  { cause: Schema.Defect() },
) {}
export const outside = <T>(ask: () => PromiseLike<T>): Effect.Effect<T, OutsideFailed> =>
  Effect.tryPromise({ try: ask, catch: (cause) => new OutsideFailed({ cause }) })
export const itself = (error: unknown): unknown =>
  error instanceof OutsideFailed || error instanceof DiskRefused ? error.cause : error
