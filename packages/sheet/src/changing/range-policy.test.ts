import { Schema } from 'effect'
import { PersonId, type EditPrincipal, type RawEdit } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { valueAt } from '../file/made-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { leaveAsOffice } from '../file/office-file.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const owner = Schema.decodeUnknownSync(PersonId)('u_1')
const writer = Schema.decodeUnknownSync(PersonId)('u_2')
const peer = Schema.decodeUnknownSync(PersonId)('u_3')
const foreign = Schema.decodeUnknownSync(PersonId)('u_4')
function by(
  person: PersonId,
  via: EditPrincipal['via'] = 'person',
  role: EditPrincipal['role'] = person === owner ? 'owner' : 'editor',
) {
  const principal: EditPrincipal = { person, via, role, member: (p) => [owner, writer, peer].includes(p) }
  return { principal }
}
const start = () =>
  openSheet(
    calculated(writtenWorkbook({ sheets: { Plan: { A1: 1, B1: 2, C1: 3, B2: 4, C2: 5, B3: 6 }, Other: { B1: 7 } } })),
  )
const policy = (range: string, grants: readonly PersonId[] | null) => ({ edit: 'rangePolicy', range, grants })
const rule = policy('Plan!B1:C2', [writer])
const write = (at: string) => ({ edit: 'setCells', at, values: [[42]] })
function request(file: OpenSheet, edits: readonly RawEdit[], guard = by(owner)) {
  return file.request(edits, contextOf(owner), atNine, guard)
}
function rejected(file: OpenSheet, attempt: () => ReturnType<OpenSheet['request']>, reason = 'not_allowed') {
  const before = file.save()
  const result = attempt()
  expect('refusal' in result ? result.refusal.refused : 'applied').toBe(reason)
  expect(file.save()).toEqual(before)
}
function placed(file: OpenSheet) {
  const result = request(file, [rule])
  expect('refusal' in result ? result.refusal.refused : 'restricted').toBe('restricted')
  return done(result)
}

it('S18 P10 permits only a current human owner to manage grants or undo a policy [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', () => {
  const file = start()
  const change = placed(file)
  const undo = policy('Plan!B1:C2', null)
  for (const guard of [by(writer), by(owner, 'agent'), by(foreign, 'person', 'owner'), by(owner, 'person', 'viewer')]) {
    rejected(file, () => request(file, [undo], guard))
    rejected(file, () => file.accept(change.undo, atNine, guard, 'undo'))
  }
  rejected(file, () => file.accept(change.undo, atNine, {}, 'undo'))
  rejected(file, () => request(file, [policy('Plan!B1:C2', [foreign])]))
  rejected(file, () => request(file, [policy('Plan!B1:C2', [peer, peer])]), 'invalid')
  rejected(file, () => request(file, [policy('Plan!X1', null)]), 'deleted')
  rejected(file, () => request(file, [policy('B1', [])]), 'invalid')
  rejected(file, () => request(file, [{ ...rule, person: writer }]), 'invalid')
  const back = done(file.accept(change.undo, atNine, by(owner), 'undo'))
  const second = openSheet(file.save())
  done(request(second, [write('Plan!B1')], by(peer)))
  done(file.accept(back.undo, atNine, by(owner), 'undo'))
  rejected(file, () => request(file, [write('Plan!B1')], by(peer)))
  done(request(file, [undo]))
  done(request(file, [write('Plan!B1')], by(peer)))
  expect(valueAt(openSnapshot(file.save()), 'Plan!B1')).toBe(42)
})

it('S18 P10 intersects range rules with current file and sheet permissions across a whole batch [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', () => {
  const file = start()
  placed(file)
  done(request(file, [policy('Plan!C1:D2', [peer]), policy('Plan!A5', [])]))
  rejected(file, () => file.request([write('Plan!B1')], contextOf(writer), atNine))
  for (const guard of [by(writer, 'agent'), by(peer), by(owner)]) {
    rejected(file, () => request(file, [write('Plan!A1'), write('Plan!C1')], guard))
    rejected(file, () => request(file, [write('Plan!A5')], guard))
  }
  rejected(file, () => request(file, [write('Plan!B1')], by(writer, 'person', 'viewer')))
  rejected(file, () =>
    request(file, [write('Plan!B1')], { principal: { ...by(writer).principal, member: () => false } }),
  )
  done(request(file, [write('Plan!B1'), write('Other!B1')], by(writer, 'agent')))
  done(request(file, [write('Plan!D2')], by(peer)))
  rejected(file, () => request(file, [{ edit: 'setStyle', range: 'Plan!A1:B1', locked: false }], by(peer)))
  rejected(file, () => request(file, [{ edit: 'setCells', at: 'Plan!A2', values: [[4, 5]] }], by(peer)))
  done(request(file, [{ edit: 'protectSheet', sheet: 'Plan', on: true }]))
  rejected(file, () => request(file, [write('Plan!B1')], by(writer)))
  const current = openSnapshot(file.save())
  expect(['Plan!A1', 'Plan!B1', 'Plan!C1', 'Plan!D2', 'Other!B1'].map((at) => valueAt(current, at))).toEqual([
    1, 42, 3, 42, 42,
  ])
})

it('S18 P10 rechecks grants on stored writes and ordinary undo after revocation [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', () => {
  const file = start()
  placed(file)
  const stored = done(request(openSheet(file.save()), [write('Plan!B1')], by(writer)))
  const actual = done(file.accept(stored.edits, atNine, by(writer)))
  done(request(file, [policy('Plan!B1:C2', [peer])]))
  rejected(file, () => file.accept(stored.edits, atNine, by(writer)))
  rejected(file, () => file.accept(actual.undo, atNine, by(writer), 'undo'))
  rejected(file, () => file.accept(stored.edits, atNine))
  done(file.accept(actual.undo, atNine, by(peer), 'undo'))
  expect(valueAt(openSnapshot(file.save()), 'Plan!B1')).toBe(2)
})

it('S18 P10 follows the protected cells across insertions and refuses to lose them during export [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', () => {
  const file = start()
  placed(file)
  done(
    request(
      file,
      [
        { edit: 'insertRows', before: 'Plan!1', count: 1 },
        { edit: 'insertColumns', before: 'Plan!A', count: 1 },
      ],
      by(peer),
    ),
  )
  const reopened = openSheet(file.save())
  done(request(reopened, [write('Plan!B1')], by(peer)))
  rejected(reopened, () => request(reopened, [write('Plan!C2')], by(peer)))
  done(request(reopened, [write('Plan!C2')], by(writer)))
  rejected(reopened, () => request(reopened, [{ edit: 'copySheet', sheet: 'Plan', name: 'Duplicate' }], by(peer)))
  rejected(reopened, () => request(reopened, [{ edit: 'deleteRows', rows: 'Plan!2:2' }], by(peer)))
  for (const copy of ['full', 'clean', 'numbers', 'refresh'] as const)
    expect(leaveAsOffice(reopened.reader, copy, atNine.now)).toMatchObject({ refused: 'unsupported' })
})
