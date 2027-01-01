import { scheduler } from 'node:timers/promises'
import { expect, it } from 'vitest'
import { MissingInterruption, startupPositions, throughInterruptions } from '../server/interruptions.ts'

it('M07 overlaps only the six startup interruptions and verifies every position through the first full reply', async () => {
  const last = startupPositions + 5
  const prepared: number[] = [],
    ran: number[] = [],
    verified: number[] = []
  let live = 0,
    peak = 0
  const total = await throughInterruptions(async (step) => {
    prepared.push(step)
    await scheduler.wait(1)
    return async () => {
      ran.push(step)
      live++
      peak = Math.max(peak, live)
      if (step >= startupPositions) expect(live).toBe(1)
      await scheduler.wait(last - step + 1)
      live--
      verified.push(step)
      return step === last
    }
  })
  const all = Array.from({ length: last + 1 }, (_, i) => i)
  expect(prepared).toEqual(all)
  expect(ran).toEqual(all)
  expect(verified.sort((a, b) => a - b)).toEqual(all)
  expect(total).toBe(last + 1)
  expect(peak).toBe(startupPositions)
})

it('M07 drains all active attempts before reporting a broken check and rejects missing interruptions', async () => {
  const finished: number[] = [],
    failure = new Error('verification failed')
  await expect(
    throughInterruptions(async (step) => async () => {
      if (step === 0) throw failure
      await scheduler.wait(10)
      finished.push(step)
      return false
    }),
  ).rejects.toBe(failure)
  expect(finished.sort((a, b) => a - b)).toEqual(Array.from({ length: startupPositions - 1 }, (_, i) => i + 1))
  await expect(throughInterruptions(async (step) => async () => step === 3)).rejects.toMatchObject({
    constructor: MissingInterruption,
    step: 3,
  })
})
