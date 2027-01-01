import { Deferred, Effect } from 'effect'
import { expect, it, vi } from 'vitest'
import { Lifetime } from './lifetime.ts'
import {
  answered,
  asked,
  begin,
  beginWith,
  guarded,
  NotDone,
  notDone,
  OneAtATime,
  onceUntilItFails,
  startedInto,
} from './page-runner.ts'

const nothing = (): void => undefined

it('U05 gives a person the words of the failure, and a program the error itself', async () => {
  const broken = new TypeError('The line broke'),
    said: string[] = []
  await expect(answered(asked(() => Promise.reject(broken)))).rejects.toBe(broken)
  await expect(answered(notDone('No room'))).rejects.toEqual(new Error('No room'))
  beginWith(notDone('No room', broken), nothing, ({ message }) => said.push(message))
  beginWith(
    guarded(
      Effect.sync(() => {
        throw broken
      }),
    ),
    nothing,
    (problem) => {
      expect(problem).toBeInstanceOf(NotDone)
      said.push(problem.message)
    },
  )
  expect(said).toEqual(['No room', 'The line broke'])
})
it('U05 starts work at once, and says nothing any more when its page has closed [cap:WORK-K1]', async () => {
  vi.useFakeTimers()
  const life = new Lifetime(),
    heard: string[] = []
  begin(Effect.sync(() => heard.push('at once')))
  expect(heard).toEqual(['at once'])
  const late = Effect.andThen(
    Effect.sleep(10),
    Effect.sync(() => heard.push('late')),
  )
  begin(late, life)
  const stop = begin(late)
  life.close()
  stop()
  begin(late, life)
  await vi.advanceTimersByTimeAsync(20)
  vi.useRealTimers()
  expect(heard).toEqual(['at once'])
})
it('U05 shares one run with everybody who asks meanwhile, and tries again only after it failed', async () => {
  let runs = 0
  const once = onceUntilItFails(
    Effect.suspend(() => {
      runs++
      return Effect.andThen(Effect.sleep(1), runs === 1 ? notDone('Not yet') : Effect.succeed(runs))
    }),
  )
  const first = [answered(once), answered(once)]
  await expect(Promise.allSettled(first)).resolves.toMatchObject([{ status: 'rejected' }, { status: 'rejected' }])
  expect(await Promise.all([answered(once), answered(once)])).toEqual([2, 2])
  expect(await answered(once)).toBe(2)
})
it('U05 finishes a shared run also when the first who asked has left [cap:WORK-K1]', async () => {
  const end = Deferred.makeUnsafe<string>()
  begin(startedInto(end, Effect.andThen(Effect.sleep(5), Effect.succeed('done'))))()
  await expect(answered(Deferred.await(end))).resolves.toBe('done')
})
it('U05 lets only the newest work go on', async () => {
  const one = new OneAtATime(),
    done: string[] = []
  const work = (name: string) =>
    Effect.andThen(
      Effect.sleep(1),
      Effect.sync(() => done.push(name)),
    )
  one.start(work('old'))
  one.start(work('new'))
  expect(one.running).toBe(true)
  await vi.waitFor(() => {
    expect(one.running).toBe(false)
  })
  one.start(work('stopped'))
  one.stop()
  expect(one.running).toBe(false)
  await answered(Effect.sleep(5))
  expect(done).toEqual(['new'])
})
