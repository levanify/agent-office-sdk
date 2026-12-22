import { expect, it } from 'vitest'
import { standingOf, type Ran } from '../../factory/release/standing.ts'

it('M04 requires the empty installation and independent signed guide before T10 owner review [cap:WORK-G1]', () => {
  const install: Ran = {
    file: 'packages/checks/src/server/guide-archives.test.ts',
    title: 'T10 installs the full dependency graph declared by the embedding guide in an empty project [cap:WORK-H4]',
    state: 'passed',
  }
  const signed: Ran = {
    file: 'packages/checks/src/beside-chat/guide-sign-in.test.ts',
    title: 'T10 creates and reopens a private budget with the signed embedding guide [cap:WORK-H4]',
    state: 'passed',
  }
  const review = (...ran: readonly Ran[]) =>
    standingOf(
      { id: 'T10', does: 'Be usable by a new developer', judge: 'Rule', unit: '5.6' },
      {
        named: new Set(['T10']),
        ran,
        units: [{ name: '5.6', needs: [], needsOwner: true }],
        officeSaid: [],
        ownerSaid: [],
      },
    ).state
  expect(review({ ...signed, title: 'T10 finds a word in a cell' })).toBe('open')
  for (const [one, other] of [
    [install, signed],
    [signed, install],
  ] satisfies [Ran, Ran][]) {
    expect(review(one)).toBe('open')
    expect(review(one, other, other)).toBe('open')
    expect(review(one, { ...other, file: 'other.test.ts' })).toBe('open')
    expect(review(one, { ...other, title: other.title + ' copy' })).toBe('open')
    expect(review(one, { ...other, state: 'did not run' })).toBe('open')
    expect(review(one, { ...other, state: 'failed' })).toBe('open')
  }
  expect(review(install, signed)).toBe('waits for the owner')
})
