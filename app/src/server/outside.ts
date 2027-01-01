import { Effect, Schema } from 'effect'
import { DiskRefused } from '@office/server/effect'

export class OutsideFailed extends Schema.TaggedError<OutsideFailed, { readonly brand: unique symbol }>()(
  'OutsideFailed',
  { cause: Schema.Defect() },
) {}
const outsideFailed = (cause: unknown): OutsideFailed => new OutsideFailed({ cause })
export const outside = <T>(ask: () => PromiseLike<T>): Effect.Effect<T, OutsideFailed> =>
  Effect.tryPromise({ try: ask, catch: outsideFailed })
export const requested = (
  address: string,
  { signal: until, ...init }: Omit<RequestInit, 'signal'> & { readonly signal?: AbortSignal } = {},
): Effect.Effect<Response, OutsideFailed> =>
  Effect.tryPromise({
    try: (signal) =>
      fetch(address, { ...init, signal: until === undefined ? signal : AbortSignal.any([signal, until]) }),
    catch: outsideFailed,
  })
export const itself = (error: unknown): unknown =>
  error instanceof OutsideFailed || error instanceof DiskRefused ? error.cause : error
