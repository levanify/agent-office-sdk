import { readAs, isRefusal, presentationControl, type actions } from '@office/core'
import { Result } from 'effect'
import type { PresentationSession, ShowState } from './presentation-session.ts'

type Command = (typeof actions.session.input.Encoded)['command']
export interface PresentationChannel {
  readonly write: (command: Command) => Promise<{ readonly session: string }>
  readonly poll: (
    session: string,
  ) => Promise<{ readonly session: string; readonly sequence: number; readonly pending?: unknown } | undefined>
}
const screenOf = ({ slide, next, previous, black, playback }: ShowState) => ({ slide, next, previous, black, playback })
export function followShow(
  local: PresentationSession,
  channel: PresentationChannel,
  schedule: (tick: () => Promise<void>) => void,
  report: (error: unknown) => void,
): () => void {
  const initial = local.read()
  if (isRefusal(initial)) {
    report(initial)
    return () => undefined
  }
  let stopped = false,
    closed = false,
    shared: string | undefined,
    revision = initial.revision,
    quiet = 0
  const active = (): boolean => !stopped
  const close = (): void => {
    stopped = true
    if (shared === undefined || closed) return
    closed = true
    void channel.write({ action: 'close', session: shared }).catch((error: unknown) => {
      report(error)
    })
  }
  const poll = async (): Promise<void> => {
    if (stopped || shared === undefined) return
    try {
      const page = await channel.poll(shared)
      if (!active()) return
      if (page === undefined || page.session !== shared) {
        close()
        report(new Error('The shared presentation ended'))
        return
      }
      const current = local.read()
      if (isRefusal(current)) {
        close()
        return
      }
      if (page.pending !== undefined || current.revision !== revision || ++quiet >= 8) {
        let rejected = false
        if (page.pending !== undefined) {
          const parsed = readAs(presentationControl, page.pending)
          rejected =
            Result.isFailure(parsed) ||
            current.revision !== revision ||
            isRefusal(local.send({ ...parsed.success, revision }))
        }
        const now = local.read()
        if (!active() || isRefusal(now)) {
          close()
          return
        }
        revision = now.revision
        quiet = 0
        await channel.write({
          action: 'report',
          session: shared,
          sequence: page.sequence,
          screen: screenOf(now),
          rejected,
        })
      }
      if (active()) schedule(poll)
    } catch (error) {
      close()
      report(error)
    }
  }
  void channel
    .write({ action: 'start', allowControl: true, screen: screenOf(initial) })
    .then(({ session }) => {
      shared = session
      if (stopped) close()
      else schedule(poll)
    })
    .catch((error: unknown) => {
      close()
      report(error)
    })
  return close
}
