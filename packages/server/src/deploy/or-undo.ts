import { Cause, Effect, Exit } from 'effect'

export const orUndo =
  <U>(undo: Effect.Effect<unknown, U>) =>
  <A, E>(work: Effect.Effect<A, E>): Effect.Effect<A, E> =>
    Effect.uninterruptibleMask((restore) =>
      Effect.gen(function* () {
        const ended = yield* Effect.exit(restore(work))
        if (Exit.isSuccess(ended)) return ended.value
        const undone = yield* Effect.exit(undo)
        return yield* Effect.failCause(
          Exit.isSuccess(undone) ? ended.cause : Cause.combine(ended.cause, Cause.die(Cause.squash(undone.cause))),
        )
      }),
    )
