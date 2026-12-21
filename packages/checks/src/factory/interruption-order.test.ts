import { scheduler } from 'node:timers/promises'
import { expect, it } from 'vitest'
import { MissingInterruption, throughInterruptions } from '../server/interruptions.ts'

it('M07 overlaps only the six startup interruptions and verifies every position through the first full reply', async () => {
  const prepared: number[] = [], ran: number[] = [], verified: number[] = []
  let live = 0, peak = 0
  const total = await throughInterruptions(async (step) => {
    prepared.push(step)
    await scheduler.wait(1)
    return async () => {
      ran.push(step)
      live++
      peak = Math.max(peak, live)
      if (step >= 6) expect(live).toBe(1)
      await scheduler.wait(12 - step)
      live--
      verified.push(step)
      return step === 11
    }
  })
  const all = Array.from({ length: 12 }, (_, i) => i)
  expect(prepared).toEqual(all)
  expect(ran).toEqual(all)
  expect(verified.sort((a, b) => a - b)).toEqual(all)
  expect(total).toBe(12)
  expect(peak).toBe(6)
})

it('M07 drains all active attempts before reporting a broken check and rejects missing interruptions', async () => {
  const finished: number[] = [], failure = new Error('verification failed')
  await expect(throughInterruptions(async (step) => async () => {
    if (step === 0) throw failure
    await scheduler.wait(10)
    finished.push(step)
    return false
  })).rejects.toBe(failure)
  expect(finished.sort((a, b) => a - b)).toEqual([1, 2, 3, 4, 5])
  await expect(throughInterruptions(async (step) => async () => step === 3)).rejects.toMatchObject({ constructor: MissingInterruption, step: 3 })
})
