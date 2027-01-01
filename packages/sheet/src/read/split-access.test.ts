import { Schema } from 'effect'
import { isRefusal, PersonId } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, done, openSheet, policyGuard } from '../changing/on-the-rich-workbook.ts'
import { objectsOf } from './objects.ts'

it('S01 shows in the preview of a split which fields land on cells that the caller may not change [cap:SH-27]', () => {
  const file = openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 'Ann,12,yes' } } })))
  done(
    file.request(
      [{ edit: 'rangePolicy', range: 'Plan!E1:E9', grants: ['u_2'] }],
      contextOf(),
      atNine,
      policyGuard('rangePolicy'),
    ),
  )
  const previewOf = (caller: string) => {
    const found = objectsOf(file.reader, {
      place: 'Plan!A1',
      after: undefined,
      split: { delimiter: ',', destination: 'D1' },
      limit: 10,
      editingAs: Schema.decodeUnknownSync(PersonId)(caller),
    })
    return isRefusal(found)
      ? found.message
      : found.objects.map((field) => [field.place, field.text, field.cell?.rangeAccess ?? 'open'])
  }
  expect([previewOf('u_3'), previewOf('u_2')]).toEqual(
    ['denied', 'allowed'].map((access) => [
      ['Plan!D1', 'Ann', 'open'],
      ['Plan!E1', '12', access],
      ['Plan!F1', 'yes', 'open'],
    ]),
  )
})
