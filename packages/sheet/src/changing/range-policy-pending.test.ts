import { Schema } from 'effect'
import { LocalCopy, PersonId, type Guard } from '@office/core'
import { expect, it } from 'vitest'
import { sheet } from '../public.ts'
import { snapshotFor } from '../read/for-role.ts'
import { atNine, calculated, contextOf, done, openSheet, ownerRange, policyGuard } from './on-the-rich-workbook.ts'

it('P10 E01 rechecks a pending range edit on reload and refuses replay after revocation [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', () => {
  const file = openSheet(calculated())
  const rule = policyGuard(ownerRange.edit)
  done(file.request([ownerRange], contextOf(), atNine, rule))
  const person = Schema.decodeUnknownSync(PersonId)('u_2')
  const snapshot = () => snapshotFor(file.reader, 'editor', undefined, undefined, person)
  const guard: Guard = { principal: { person, role: 'editor', via: 'person', member: (id) => id === person } }
  const copy = new LocalCopy(sheet, snapshot(), 1, () => guard)
  const write = { edit: 'setCells', at: 'Revenue!B3', values: [[42]] }
  const change = copy.edit([write], contextOf(person), 'first', 'Input')
  expect(change).toHaveProperty('turn', 1)
  if ('refusal' in change) throw Error(change.refusal.message)
  expect(copy.reload(snapshot(), 1, new Set())).toEqual([])
  expect(copy.waiting).toHaveLength(1)
  done(file.request([{ ...ownerRange, grants: [] }], contextOf(), atNine, rule))
  const lost = copy.reload(snapshot(), 2, new Set())
  expect(lost).toMatchObject([{ changeId: 'first', reason: 'not_allowed' }])
  expect(copy.waiting).toHaveLength(0)
  expect(copy.again(change.recorded.edits, 'retry', 'Tried again')).toMatchObject({
    refusal: { refused: 'not_allowed' },
  })
  expect(copy.edit([write], contextOf('u_1'), 'spoof', 'Another author')).toMatchObject({
    refusal: { refused: 'not_allowed' },
  })
  expect(copy.waiting).toHaveLength(0)
})
