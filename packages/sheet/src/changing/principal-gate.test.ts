import { Schema } from 'effect'
import { OpenArtifact, PersonId, refuse, type Refusal, type Touch } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { placeOfCell } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sheet } from '../public.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'

const principal = {
  person: Schema.decodeUnknownSync(PersonId)('u_2'),
  role: 'editor',
  via: 'agent',
  member: () => true,
} as const
const guard = { principal, allow: () => undefined }
const start = () => calculated(writtenWorkbook({ sheets: { Plan: { A1: 2, B1: 3 } } }))
const input = { edit: 'setCells', at: 'Plan!B1', values: [[42]] }
const refuseInput = () => refuse('not_allowed', 'This input has a range restriction')
type Policy = (
  reader: WorkbookReader,
  change: { readonly kind: 'edit' | 'settled'; readonly edit?: string; readonly touches: readonly Touch[] },
  subject: { readonly person: PersonId; readonly via: 'person' | 'agent' } | undefined,
) => Refusal | undefined
const policy: Policy = (reader, change, subject) => {
  if (change.kind === 'settled') return undefined
  if (subject?.person !== principal.person) return refuseInput()
  if (change.edit === 'setCells' && reader.sheets.length > 1 && change.touches.some((t) => 'writes' in t))
    return refuseInput()
  return undefined
}

it('S18 P10 consults the current workbook and bound principal before each operation in a batch [cap:SH-71]', () => {
  const bytes = start()
  const file = new OpenArtifact({ ...sheet, authorize: policy }, bytes)
  const before = file.save()
  const attempt = file.request([{ edit: 'addSheet', name: 'Other' }, input], contextOf('u_1'), atNine, guard)
  expect('refusal' in attempt ? [attempt.index, attempt.refusal.refused] : 'applied').toEqual([1, 'not_allowed'])
  expect(file.save()).toEqual(before)
  expect(file.request([input], contextOf('u_2'), atNine)).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(file.save()).toEqual(before)
  done(file.request([input], contextOf('u_1'), atNine, guard))
})

it('S18 P10 rechecks a new principal before applying recorded writes or inverses [cap:SH-71]', () => {
  const bytes = start()
  const recorded = done(openSheet(bytes).request([input], contextOf('u_2'), atNine))
  const file = new OpenArtifact({ ...sheet, authorize: policy }, bytes)
  const before = file.save()
  const other = { ...guard, principal: { ...principal, person: Schema.decodeUnknownSync(PersonId)('u_3') } }
  expect(file.accept(recorded.edits, atNine, other)).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(file.save()).toEqual(before)
  const accepted = done(file.accept(recorded.edits, atNine, guard))
  const after = file.save()
  expect(file.accept(accepted.undo, atNine, other, 'undo')).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(file.save()).toEqual(after)
  done(file.accept(accepted.undo, atNine, guard, 'undo'))
  expect(file.save()).toEqual(before)
})

it('S18 P10 rolls back a recalculation that reports a restricted derived write [cap:SH-71]', () => {
  const bytes = calculated(writtenWorkbook({ sheets: { Plan: { A1: '=B1*2', B1: 3 } } }))
  const check: Policy = (_reader, change, subject) =>
    change.kind === 'settled' && subject?.via === 'agent' && change.touches.length > 0 ? refuseInput() : undefined
  const file = new OpenArtifact(
    {
      ...sheet,
      authorize: check,
      settle: (book: Workbook, context: Parameters<typeof sheet.settle>[1]) => {
        const actual = sheet.settle(book, context)
        const first = book.sheets[0],
          row = first?.rows.keyAt(1),
          column = first?.columns.keyAt(1)
        if (!actual || !first || row === undefined || column === undefined) throw new Error('The fixture has no result')
        const meant: Touch[] = [{ writes: placeOfCell(first.id, row, column), what: 'meaning' }]
        return { ...actual, meant }
      },
    },
    bytes,
  )
  const before = file.save()
  expect(file.request([input], contextOf('u_1'), atNine, guard)).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(file.save()).toEqual(before)
})
