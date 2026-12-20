import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const host = { context: shelfContext }
function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('S09 keeps original and copied formulas independent when tabs change order [cap:SH-01]', () => {
  const book = workbooks.create('Budget', host)
  accepted(accepted(book.range('Sheet1!A1:B1')).set([[5, '=A1*3']]))
  accepted(book.edit([{ edit: 'copySheet', sheet: 'Sheet1', name: 'Plan' }]))
  const retained = accepted(book.range('Plan!A1'))
  accepted(book.edit([{ edit: 'moveSheet', sheet: 'Plan', position: 1 }]))
  accepted(retained.set([[8]]))
  expect(book.outline()).toMatchObject({ outline: expect.arrayContaining([expect.objectContaining({ place: 'Plan' })]) })
  expect(accepted(book.outline()).outline[0]?.place).toBe('Plan')
  expect(book.edit([{ edit: 'copySheet', sheet: 'Sheet1', name: 'Plan' }])).toHaveProperty('refused')
  const copy = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Budget.xlsx', host))
  expect(accepted(copy.outline()).outline[0]?.place).toBe('Plan')
  expect(accepted(accepted(copy.range('Plan!B1')).read()).cells).toMatchObject([[{ value: 24 }]])
  expect(accepted(accepted(copy.range('Sheet1!B1')).read()).cells).toMatchObject([[{ value: 15 }]])
  accepted(book.undo())
  accepted(book.undo())
  expect(accepted(book.outline()).outline[0]?.place).toBe('Sheet1')
  accepted(book.undo())
  expect(retained.read()).toHaveProperty('refused', 'deleted')
  accepted(book.redo())
  expect(accepted(retained.read()).cells).toMatchObject([[{ value: 5 }]])
})

it('S02 S03 S04 S10 keeps a named range and a moved column through row insertion, deletion and undo [cap:SH-02]', () => {
  const book = workbooks.create('Inputs', host)
  accepted(book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [[1, 10, 20, 30, '=B1+SUM(Prices)']] },
    { edit: 'setName', name: 'Prices', means: 'Sheet1!C1:D1' },
  ]))
  const price = accepted(book.range('Sheet1!B1'))
  accepted(book.edit([
    { edit: 'moveAxes', range: 'Sheet1!B:B', before: 'Sheet1!E:E' },
    { edit: 'insertRows', before: 'Sheet1!1:1', count: 1 },
  ]))
  expect(accepted(accepted(book.range('Sheet1!D2:E2')).read()).cells).toMatchObject([[{ value: 10 }, { value: 60 }]])
  accepted(book.edit([{ edit: 'deleteRows', rows: 'Sheet1!2:2' }]))
  expect(price.read()).toHaveProperty('refused', 'deleted')
  accepted(book.undo())
  expect(accepted(price.read()).cells).toMatchObject([[{ value: 10 }]])
  const copy = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Inputs.xlsx', host))
  expect(accepted(accepted(copy.range('Prices')).read()).cells).toMatchObject([[{ value: 20 }, { value: 30 }]])
  expect(accepted(accepted(copy.range('Sheet1!E2')).read()).cells).toMatchObject([[{ value: 60 }]])
  accepted(book.undo())
  expect(accepted(accepted(book.range('Sheet1!B1:E1')).read()).cells).toMatchObject([[{ value: 10 }, { value: 20 }, { value: 30 }, { value: 60 }]])
})
