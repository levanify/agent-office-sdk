import { Schema } from 'effect'
import { Amount, isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { worked } from '../calculator/worked-workbook.ts'
import { objectsOf } from './objects.ts'
function inspect(book: ReturnType<typeof worked>['book'], place: string) {
  const result = objectsOf(book, { place, after: undefined, limit: 1 })
  if (isRefusal(result)) throw new Error(result.message)
  return result.objects[0]?.cell
}
it('N05 L05 explains nested percentage and comparison operations in calculation order and carries spreadsheet errors [cap:SH-46]', () => {
  const current = worked({ A1: 8, B1: '=-(A1*25%)+3=1', C1: '=5/(2-2)', D1: '=4' })
  expect(current.values('B1', 'C1', 'D1')).toEqual([true, '#DIV/0!', 4])
  expect(inspect(current.book, 'S!B1')).toHaveProperty('evaluation', {
    state: 'complete',
    steps: [
      { operation: 'read', at: 'S!A1', result: 8 },
      { operation: 'percent', input: 25, result: 0.25 },
      { operation: '*', left: 8, right: 0.25, result: 2 },
      { operation: 'negate', input: 2, result: -2 },
      { operation: '+', left: -2, right: 3, result: 1 },
      { operation: '=', left: 1, right: 1, result: true },
    ],
  })
  expect(inspect(current.book, 'S!C1')).toHaveProperty('evaluation', {
    state: 'complete',
    steps: [
      { operation: '-', left: 2, right: 2, result: 0 },
      { operation: '/', left: 5, right: 0, result: { error: '#DIV/0!' } },
    ],
  })
  expect(inspect(current.book, 'S!D1')).toHaveProperty('evaluation', {
    state: 'complete',
    steps: [{ operation: 'value', result: 4 }],
  })
  expect(inspect(current.book, 'S!A1')).not.toHaveProperty('evaluation')
})
it('N05 L05 refuses to disclose intermediate values when a precedent is hidden, restricted or stale [cap:SH-46]', () => {
  const current = worked({ A1: 87, B2: '=(A1-80)*3' })
  const { book } = current,
    at = book.find('S!A1'),
    target = book.find('S!B2')
  if (!at || !target) throw new Error('Missing fixture')
  const hidden = { hidden: true, level: Schema.decodeUnknownSync(Amount)(0), folded: false }
  const restricted = () =>
    expect(inspect(book, 'S!B2')).toHaveProperty('evaluation', { state: 'unavailable', reason: 'restricted' })
  book.putRowSize(at.sheet.id, at.area.fromRow, hidden)
  restricted()
  book.putRowSize(at.sheet.id, at.area.fromRow, undefined)
  book.putPart(at.sheet.id, 'rangePolicies', [{ area: at.area, grants: [] }])
  restricted()
  book.putPart(at.sheet.id, 'rangePolicies', [])
  book.putResult(target.sheet.id, target.area.fromRow, target.area.fromColumn, { state: 'saved', value: 21 })
  expect(inspect(book, 'S!B2')).toHaveProperty('evaluation', { state: 'unavailable', reason: 'not_current' })
  book.putResult(target.sheet.id, target.area.fromRow, target.area.fromColumn, { state: 'calculated', value: 20 })
  expect(inspect(book, 'S!B2')).toHaveProperty('evaluation', { state: 'unavailable', reason: 'not_current' })
})
it('N05 L05 refuses unsupported syntax and long expressions without returning an incomplete prefix [cap:SH-46]', () => {
  const current = worked(
    {
      A1: 1,
      B1: '=A1+SUM(A1:A1)',
      C1: '=A1+"2"',
      D1: '=A1+' + '1+'.repeat(64) + '1',
      E1: '=A1+' + '1+'.repeat(62) + '1',
      F1: '=A1+Rate',
    },
    { names: { Rate: '=2' } },
  )
  for (const cell of ['B1', 'C1', 'F1'])
    expect(inspect(current.book, 'S!' + cell)).toHaveProperty('evaluation', {
      state: 'unavailable',
      reason: 'unsupported',
    })
  expect(inspect(current.book, 'S!D1')).toHaveProperty('evaluation', { state: 'unavailable', reason: 'limit' })
  expect(inspect(current.book, 'S!E1')).toHaveProperty('evaluation.steps.length', 64)
})
