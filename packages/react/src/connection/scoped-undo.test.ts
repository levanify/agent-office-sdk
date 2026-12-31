import { Effect } from 'effect'
import { expect, it } from 'vitest'
import { Failure } from './failure.ts'
import { OwnSteps, type OwnStepsParts } from './own-steps.ts'

function history(undo: OwnStepsParts['undo']) {
  const errors: string[] = []
  const steps = new OwnSteps({
    undo,
    changed: () => undefined,
    tell: (message) => {
      errors.push(message)
    },
    toReview: () => {
      throw new Error('unexpected review')
    },
    toApprove: () => {
      throw new Error('unexpected approval')
    },
  })
  return { steps, errors }
}
const done = (change: string) => ({ status: 'done' as const, request: 'q_1', seen: 's_1', generation: 'g1', change })
it('E08 reverts a saved refresh once, keeps the next edit and ignores old controls after redo [cap:SL-33]', async () => {
  const calls: string[] = []
  const { steps, errors } = history((change) => {
    calls.push(change)
    return Effect.succeed(done('answer-' + calls.length))
  })
  steps.sent('request-1', 'frame')
  expect(steps.undoFor('frame')).toBeUndefined()
  steps.saved('request-1', 'refresh')
  steps.sent('request-2')
  steps.saved('request-2', 'notes')
  const revert = steps.undoFor('frame')
  if (revert === undefined) throw new Error('Saved refresh unavailable')
  await Promise.all([revert(), revert()])
  expect(calls).toEqual(['refresh'])
  expect(steps.undoFor('frame')).toBeUndefined()
  await steps.redo()
  await revert()
  expect(calls).toEqual(['refresh', 'answer-1'])
  await steps.undoFor('frame')?.()
  await steps.undo()
  expect(calls).toEqual(['refresh', 'answer-1', 'answer-2', 'notes'])
  expect(errors).toEqual([])
})
it('E08 retains exactly the intended refresh after a transient undo failure [cap:SL-33]', async () => {
  const calls: string[] = []
  const { steps, errors } = history((change) => {
    calls.push(change)
    return calls.length === 1
      ? Effect.fail(new Failure({ reason: 'offline', message: 'Disconnected' }))
      : Effect.succeed(done('reverted'))
  })
  steps.sent('request-1', 'frame')
  steps.saved('request-1', 'refresh')
  steps.sent('request-2')
  steps.saved('request-2', 'notes')
  await steps.undoFor('frame')?.()
  expect(errors).toHaveLength(1)
  await steps.undoFor('frame')?.()
  await steps.undo()
  expect(calls).toEqual(['refresh', 'refresh', 'notes'])
})
