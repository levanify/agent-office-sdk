import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { madeFile, opened, put } from './made-file.ts'
import { leaveAsOffice } from './office-file.ts'
function review(count: number, replace: boolean) {
  const names = Array.from({ length: count }, (_, i) => 'p' + i + '.bin')
  const bytes = madeFile({
    sheets: [{}],
    workbook: {
      relations: names
        .map(
          (name, i) => '<Relationship Id="p' + i + '" Type="https://example.test/custom/data" Target="' + name + '"/>',
        )
        .join(''),
    },
    types: names.map((n) => '<Override PartName="/xl/' + n + '" ContentType="application/octet-stream"/>').join(''),
    parts: Object.fromEntries(names.map((n) => ['xl/' + n, Uint8Array.of(4)])),
  })
  const book = opened(bytes)
  put(book, 'A1', { typed: 12 })
  for (const name of names) book.putKept('xl/' + name, replace ? Uint8Array.of(5) : undefined)
  const out = leaveAsOffice(book, 'full', '2026-12-19T00:00:00Z')
  if (isRefusal(out)) throw Error(out.message)
  return out
}
it('F05 distinguishes changed and missing workbook parts and bounds the finding count [cap:SH-73]', () => {
  expect(review(1, true)).toMatchObject({ notes: ['Unrecognized workbook part 1 changed.'] })
  expect(review(1, false)).toMatchObject({ notes: ['Unrecognized workbook part 1 is missing.'] })
  const summary = review(12, false)
  expect(summary).toMatchObject({
    notes: [
      ...Array.from({ length: 7 }, (_, i) => 'Unrecognized workbook part ' + (i + 1) + ' is missing.'),
      '5 more workbook findings.',
    ],
  })
})
