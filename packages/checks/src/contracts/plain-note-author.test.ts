import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accept<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('S26 preserves a plain note when a display name resembles an Excel thread author [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', () => {
  const observations = []
  for (const authorName of ['West', 'tc=West', 'tc={11111111-2222-3333-4444-555555555555}']) {
    const context = { ...shelfContext(), authorName }
    const host = { context: () => context }
    const book = workbooks.create('Regions', host)
    try {
      accept(
        book.edit([
          { edit: 'setCells', at: 'Sheet1!C7', values: [[42]] },
          { edit: 'setNote', cell: 'Sheet1!C7', text: 'Tax included' },
          { edit: 'addComment', at: 'Sheet1!D7', text: 'Please confirm' },
          { edit: 'insertRows', before: 'Sheet1!7', count: 1 },
        ]),
      )
      const read = () => accept(book.objects('Sheet1!C8')).objects[0]?.cell
      expect(read()).toMatchObject({ value: 42, note: 'Tax included' })
      const copy = accept(workbooks.importOffice(accept(book.exportOffice('full')).bytes, 'Regions.xlsx', host))
      try {
        const target = accept(copy.objects('Sheet1!C8')).objects[0]?.cell
        observations.push({ authorName, note: target?.note, value: target?.value })
        expect(accept(copy.objects('Sheet1!D8')).objects[0]?.cell).not.toHaveProperty('note')
        expect(copy.edit([{ edit: 'setNote', cell: 'Sheet1!D8', text: 'Not a thread' }])).toHaveProperty(
          'refused',
          'in_the_way',
        )
      } finally {
        copy.dispose()
      }
    } finally {
      book.dispose()
    }
  }
  expect(observations).toEqual([
    { authorName: 'West', note: 'Tax included', value: 42 },
    { authorName: 'tc=West', note: 'Tax included', value: 42 },
    { authorName: 'tc={11111111-2222-3333-4444-555555555555}', note: 'Tax included', value: 42 },
  ])
})
