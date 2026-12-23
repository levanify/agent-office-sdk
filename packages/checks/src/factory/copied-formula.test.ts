import { expect, it } from 'vitest'
import { proofWith } from './failure-at.ts'

it('M04 refuses the first failures of copied charts and ranges after their test reads another cell [cap:WORK-G1]', async () => {
  for (const name of ['sh-01-chart-06b74bdf-red.json', 'sh-01-range-06b74bdf-red.json']) {
    expect(await proofWith('SH-01', name, 'the failure')).toBe('accepted')
    await expect(proofWith('SH-01', name, 'today')).rejects.toThrow()
  }
})
