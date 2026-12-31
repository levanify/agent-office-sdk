import { readAs, isRefusal, presentationControl, type actions } from '@office/core'
import { Lifetime, type Stop } from '@office/draw/editor'
import { begin } from '@office/draw/editor/effect'
import { Effect, Result } from 'effect'
import type { PresentationSession, ShowState } from './presentation-session.ts'

type Command = (typeof actions.session.input.Encoded)['command']
export interface PresentationChannel {
  readonly write: (command: Command) => Promise<{ readonly session: string }>
  readonly poll: (
    session: string,
  ) => Promise<{ readonly session: string; readonly sequence: number; readonly pending?: unknown } | undefined>
}
const between = 1_000
const shares = <T>(start: () => Promise<T>): Effect.Effect<T, unknown> =>
  Effect.tryPromise({ try: start, catch: (error) => error })
const screenOf = ({ slide, next, previous, black, playback }: ShowState) => ({ slide, next, previous, black, playback })
export function followShow(
  local: PresentationSession,
  channel: PresentationChannel,
  report: (error: unknown) => void,
): Stop {
  const initial = local.read()
  if (isRefusal(initial)) {
    report(initial)
    return () => undefined
  }
  const polling = new Lifetime()
  let closed = false,
    shared: string | undefined,
    revision = initial.revision,
    quiet = 0
  const orReport = (work: Effect.Effect<unknown, unknown>, first: () => void): Effect.Effect<void> =>
    Effect.match(work, {
      onSuccess: () => undefined,
      onFailure: (error) => {
        first()
        report(error)
      },
    })
  const ends = (session: string) => shares(() => channel.write({ action: 'close', session }))
  const close = (): void => {
    polling.close()
    if (shared === undefined || closed) return
    closed = true
    begin(orReport(ends(shared), () => undefined))
  }
  const poll = (session: string) =>
    Effect.gen(function* () {
      const page = yield* shares(() => channel.poll(session))
      if (page?.session !== session) {
        close()
        report(new Error('The shared presentation ended'))
        return
      }
      const current = local.read()
      if (isRefusal(current)) {
        close()
        return
      }
      if (page.pending === undefined && current.revision === revision && ++quiet < 8) return
      const wanted = page.pending === undefined ? undefined : readAs(presentationControl, page.pending),
        rejected =
          wanted !== undefined &&
          (Result.isFailure(wanted) ||
            current.revision !== revision ||
            isRefusal(local.send({ ...wanted.success, revision })))
      const now = local.read()
      if (!polling.open || isRefusal(now)) {
        close()
        return
      }
      revision = now.revision
      quiet = 0
      yield* shares(() =>
        channel.write({ action: 'report', session, sequence: page.sequence, screen: screenOf(now), rejected }),
      )
    })
  const start = Effect.map(
    shares(() => channel.write({ action: 'start', allowControl: true, screen: screenOf(initial) })),
    ({ session }) => {
      shared = session
      if (polling.open)
        begin(orReport(Effect.forever(Effect.delay(poll(session), between), { disableYield: true }), close), polling)
      else close()
    },
  )
  begin(orReport(start, close))
  return close
}
