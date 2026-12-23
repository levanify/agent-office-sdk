import { expect, it } from 'vitest'
import { proofWith } from './failure-at.ts'

it('M04 refuses the first failures of protected ranges after the formula of their test was edited [cap:WORK-G1]', async () => {
  for (const name of ['sh-71-accept-0075ae68-red.json', 'sh-71-batch-0075ae68-red.json']) {
    expect(await proofWith('SH-71', name, 'the failure')).toBe('accepted')
    await expect(proofWith('SH-71', name, 'today')).rejects.toThrow()
  }
})
