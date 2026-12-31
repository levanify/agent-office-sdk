import { Schema } from 'effect'
import { Address, Amount, ArtifactId, isRefusal, type Context, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function budget() {
  let next = 0
  const linked: Context['linked'] = (artifact, address) => ({
    artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
    address: Schema.decodeUnknownSync(Address)(address),
    revision: 1,
    mark: 'number',
    old: false,
    rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(90) }]],
    shown: [['90']],
    format: undefined,
  })
  return workbooks.create('Budget', {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'local',
      ids: { next: () => 'step' + ++next },
      upload: () => undefined,
      linked,
    }),
  })
}
it('N05 L05 withholds arithmetic operands from hidden and linked inputs without returning a partial step list [cap:SH-46]', () => {
  const book = budget()
  try {
    value(
      book.edit([
        { edit: 'addSheet', name: 'Rates' },
        { edit: 'setCells', at: 'Rates!C1', values: [[15]] },
        { edit: 'linkTo', at: 'Sheet1!A1', artifact: 'a_other', address: 'Sheet1!B2' },
        { edit: 'setCells', at: 'Sheet1!B2', values: [['=3+Rates!C1', '=5+A1']] },
      ]),
    )
    const inspection = (address: string) => value(book.objects(address)).objects[0]?.cell
    const withheld = { state: 'unavailable', reason: 'restricted' }
    expect(inspection('Sheet1!B2')).toHaveProperty('evaluation.state', 'complete')
    expect(inspection('Sheet1!C2')).toHaveProperty('evaluation', withheld)
    value(book.edit([{ edit: 'setHidden', columns: 'Rates!C:C', hidden: true }]))
    expect(inspection('Sheet1!B2')).toHaveProperty('evaluation', withheld)
    value(book.undo())
    expect(inspection('Sheet1!B2')).toHaveProperty('evaluation.state', 'complete')
    value(book.edit([{ edit: 'setSheetView', sheet: 'Rates', hidden: true }]))
    expect(inspection('Sheet1!B2')).toHaveProperty('evaluation', withheld)
  } finally {
    book.dispose()
  }
})
it('N10 L05 explains why an iterative result cannot be replayed as one arithmetic pass [cap:SH-46]', () => {
  const book = budget()
  try {
    value(book.edit([{ edit: 'setCalculation', loops: true, loopCount: 30, loopChange: 0.2 }]))
    value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[2, '=B1/2+A1']] }]))
    const object = value(book.objects('Sheet1!B1')).objects[0]?.cell
    expect(object).toMatchObject({
      iteration: { state: 'converged', rounds: 5, residual: 0.125 },
      evaluation: { state: 'unavailable', reason: 'cycle' },
    })
  } finally {
    book.dispose()
  }
})
