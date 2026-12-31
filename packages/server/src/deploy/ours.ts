import { Effect, type Schema } from 'effect'

export const ours = <T>(read: Effect.Effect<T, Schema.SchemaError>): Effect.Effect<T> =>
  Effect.catchTag(read, 'SchemaError', (error) => Effect.die(error))
