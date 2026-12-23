import { expect, it } from 'vitest'
import { proofWith } from './failure-at.ts'

it('M04 refuses the first failure of an erased citation after its test sorts the comments [cap:WORK-G1]', async () => {
  for (const name of ['do-58-removed-15f1be68-red.json']) {
    expect(await proofWith('DO-58', name, 'the failure')).toBe('accepted')
    await expect(proofWith('DO-58', name, 'today')).rejects.toThrow()
  }
})
