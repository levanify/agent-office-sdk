import { it, expect } from 'vitest'
import { bindingErrors } from '../../factory/expanded/proof.ts'
import type { Claim } from '../../factory/expanded/assess.ts'

it('M04 binds original review logic only to its own factory capability [cap:WORK-G1]', () => {
  const path = 'packages/checks/factory/release/original-review.ts'
  const digest = 'a'.repeat(64)
  const file = 'packages/checks/src/factory/original-review.test.ts'
  const claim: Claim = {
    id: 'WORK-G1',
    stage: 'partial',
    sources: [{ path, digest }],
    tests: [{ file, digest, title: 'M04 checks the evidence [cap:WORK-G1]', covers: ['behavior'] }],
    receipts: [],
  }
  expect(bindingErrors(claim, [])).toEqual([])
  expect(bindingErrors(claim, [path, file]).join(' ')).toContain('red proof')
  expect(bindingErrors({ ...claim, id: 'ACTION-EDIT' }, []).join(' ')).toContain(path)
  for (const other of [
    file,
    'packages/checks/factory/release/standing.ts',
    'packages/checks/src/server/test-office.ts',
  ]) {
    expect(bindingErrors({ ...claim, sources: [{ path: other, digest }] }, []).join(' ')).toContain(other)
  }
})

it('M04 withholds unsupported batch, file, calculation and search claims [cap:WORK-G1]', async () => {
  const { coverageGap } = await import('../../factory/release/original-review.ts')
  for (const id of ['A08', 'F06', 'N02', 'N20', 'T02', 'T08']) {
    const gap = coverageGap(id, [{ file: 'other.test.ts', title: id + ' reads a file', state: 'passed' }])
    expect(gap ?? '').toContain('Coverage review required for ' + id)
  }
})
