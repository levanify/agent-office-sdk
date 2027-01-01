import { Effect } from 'effect'
import type { Steps } from '@office/core'
import { expect, it } from 'vitest'
import { inTurns } from './in-turns.ts'

const others = (): Effect.Effect<void> => Effect.promise(() => Promise.resolve())

function* busy(milliseconds: number): Steps<string> {
  const until = performance.now() + milliseconds
  while (performance.now() < until) yield
  return 'open'
}
it('T14 answers others while a large file opens [cap:WORK-H1]', async () => {
  const order: string[] = [],
    large = Effect.runPromise(inTurns(() => busy(400), others)).then((said) => order.push(said)),
    small = Effect.runPromise(inTurns(() => busy(1), others)).then(() => order.push('small'))
  await Promise.all([large, small])
  expect(order).toEqual(['small', 'open'])
})
it('T14 passes on why a file could not be opened [cap:WORK-H1]', async () => {
  const problem = new Error('This file is damaged')
  function* damaged(): Steps<string> {
    yield
    throw problem
  }
  await expect(Effect.runPromise(inTurns(damaged, others))).rejects.toBe(problem)
})
