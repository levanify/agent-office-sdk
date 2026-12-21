import { expect, it } from 'vitest'
import { standingOf } from '../../factory/release/standing.ts'

it('M04 withholds original claims when unrelated passing cases share a prefix', () => {
  const flagged = [
    'A04',
    'A11',
    'C02',
    'C03',
    'G01',
    'N15',
    'P07',
    'P10',
    'R03',
    'R08',
    'S05',
    'T06',
    'T09',
    'T10',
    'T11',
    'T12',
    'T13',
    'U02',
    'V02',
  ]
  for (const id of flagged) {
    const result = standingOf(
      { id, does: 'Reviewed requirement', judge: 'Rule', unit: '1.3' },
      {
        named: new Set([id]),
        ran: [{ file: 'undo.test.ts', title: id + ' undoes an edit', state: 'passed' }],
        units: [],
        ownerSaid: [],
        officeSaid: [],
      },
    )
    expect(result.state, id).toBe('open')
    expect(result.why).toContain('Coverage review')
  }
})
