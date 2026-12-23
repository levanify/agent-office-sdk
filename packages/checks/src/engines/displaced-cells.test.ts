import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('S29 identifies moved and lost addresses before merging across and restores displaced formulas with undo [cap:SH-04]', () => {
  const book = workbooks.create('Inputs', { context: shelfContext }),
    range = 'Sheet1!A1:B2'
  const values = () =>
    accepted(accepted(book.range(range)).read()).cells.map((line) => line.map((c) => c.value ?? null))
  const xml = () =>
    new TextDecoder().decode(unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [null, 'Protected title'],
          [30, '=A2*2'],
        ],
      },
    ]),
  )
  const original = book.revision
  const across = { edit: 'mergeCells', range, how: 'across' } as const
  const reject = book.edit([across])
  expect(reject).toHaveProperty('refused', 'would_lose')
  expect(isRefusal(reject) && reject.message).toContain('Move B1 to A1')
  expect(isRefusal(reject) && reject.message).toContain('Remove B2')
  expect(isRefusal(reject) && reject.message).not.toContain('Protected title')
  expect(book.revision).toBe(original)
  expect(values()).toEqual([
    [null, 'Protected title'],
    [30, 60],
  ])
  accepted(book.edit([{ ...across, contentMayGo: true }]))
  expect(xml()).toContain('ref="A1:B1"')
  expect(xml()).toContain('ref="A2:B2"')
  accepted(book.edit([{ edit: 'mergeCells', range, how: 'split' }]))
  expect(values()).toEqual([
    ['Protected title', null],
    [30, null],
  ])
  expect(xml()).not.toContain('<mergeCell ')
  accepted(book.undo())
  expect(xml()).toContain('ref="A2:B2"')
  accepted(book.undo())
  expect(values()).toEqual([
    [null, 'Protected title'],
    [30, 60],
  ])
  accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[40]] }]))
  expect(values()).toEqual([
    [null, 'Protected title'],
    [40, 80],
  ])
  book.dispose()
})
