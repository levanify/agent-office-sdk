import { Effect } from 'effect'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { PresentationSession } from './presentation-session.ts'
import { followShow, type PresentationChannel } from './remote-show.ts'

beforeEach(() => {
  vi.useFakeTimers()
})
afterEach(() => {
  vi.useRealTimers()
})
const aSecond = () => vi.advanceTimersByTimeAsync(1_000)
function shared() {
  const local = new PresentationSession(),
    seen: string[] = [],
    calls: string[] = [],
    asks = { pending: true }
  local.begin(['a', 'b', 'c'], 'a', (screen) => {
    seen.push(screen?.slide ?? 'end')
  })
  const channel: PresentationChannel = {
    write: (command) =>
      Effect.sync(() => {
        calls.push(
          command.action === 'report'
            ? [command.action, command.screen.slide, command.rejected].join(' ')
            : command.action,
        )
        return { session: 'show' }
      }),
    poll: () =>
      Effect.sync(() => ({
        session: 'show',
        sequence: 2,
        ...(asks.pending ? { pending: { action: 'next' } } : {}),
      })),
  }
  return { local, seen, calls, asks, channel }
}

it('D12 only applies controls to the slide the presenter shared and stops polling after withdrawal', async () => {
  const { local, seen, calls, asks, channel } = shared()
  const close = followShow(local, channel, () => {
    throw new Error('Unexpected disconnect')
  })
  expect(calls).toEqual(['start'])
  await aSecond()
  expect(seen).toEqual(['a', 'b'])
  asks.pending = false
  local.send({ action: 'previous', revision: 2 })
  asks.pending = true
  await aSecond()
  expect(calls).toEqual(['start', 'report b false', 'report a true'])
  expect(seen).toEqual(['a', 'b', 'a'])
  close()
  close()
  await aSecond()
  expect(calls).toEqual(['start', 'report b false', 'report a true', 'close'])
})

it('D12 ends the shared show when it was stopped before the server had answered, and once when the line breaks', async () => {
  const { local, calls, channel } = shared(),
    problems: unknown[] = []
  let answers = (): void => undefined
  const slow: PresentationChannel = {
    ...channel,
    write: (command) =>
      command.action === 'start'
        ? Effect.callback((resume) => {
            answers = () => {
              resume(channel.write(command))
            }
          })
        : channel.write(command),
  }
  followShow(local, slow, (problem) => {
    problems.push(problem)
  })()
  answers()
  await aSecond()
  expect(calls).toEqual(['start', 'close'])
  const broken = new Error('The line broke')
  followShow(local, { ...channel, poll: () => Effect.fail(broken) }, (problem) => {
    problems.push(problem)
  })
  await vi.advanceTimersByTimeAsync(3_000)
  expect(calls).toEqual(['start', 'close', 'start', 'close'])
  expect(problems).toEqual([broken])
})
