import { it, expect } from 'vitest'
import { bindingErrors, reviewTest } from '../../factory/expanded/proof.ts'
import type { Claim } from '../../factory/expanded/assess.ts'

it('M04 requires precise roadmap evidence without accepting unrelated factory files [cap:WORK-G1]', () => {
  const file = 'packages/checks/src/factory/active-roadmap.test.ts'
  const digest = 'a'.repeat(64)
  for (const path of [
    'packages/checks/factory/expanded/v1.ts',
    'packages/checks/factory/release.ts',
    'packages/checks/factory/reports/catalogue-browser.ts',
    'packages/checks/factory/reports/feature-catalogue.ts',
  ]) {
    const claim: Claim = {
      id: 'WORK-G1',
      stage: 'partial',
      sources: [{ path, digest }],
      tests: [{ file, digest, title: 'M04 checks active scope [cap:WORK-G1]', covers: ['behavior'] }],
      receipts: [],
    }
    expect(bindingErrors(claim, [])).toEqual([])
    expect(bindingErrors(claim, [path]).join(' ')).toContain('missing changed test')
    expect(bindingErrors(claim, [path, file]).join(' ')).toContain('missing red proof')
    expect(bindingErrors({ ...claim, id: 'WORK-H4' }, []).join(' ')).toContain(path)
    for (const other of [file, 'packages/checks/factory/reports/status.ts']) {
      expect(bindingErrors({ ...claim, sources: [{ path: other, digest }] }, []).join(' ')).toContain(other)
    }
  }
  expect(reviewTest(file)).toBe(true)
  expect(reviewTest('packages/checks/src/factory/roadmap-binding.test.ts')).toBe(true)
  expect(reviewTest('packages/checks/src/factory/small-repository.ts')).toBe(false)
})
