import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let count = 0
  return { context: () => ({ now: '2026-12-20T11:00:00.000Z', author: 'owner', ids: { next: () => 'row' + ++count }, linked: () => undefined, upload: () => undefined }) }
}

it('S11 compares results to a fresh session and an independent grouping after each seeded edit', () => {
  const book = workbooks.create('Refresh', host())
  let seed = 4087
  const draw = (limit: number): number => { seed = seed * 16807 % 2147483647; return seed % limit }
  const records = Array.from({ length: 60 }, (_, i) => ({ team: i % 3, quarter: i % 2, amount: draw(100) - 50 }))
  const data = records.map((r) => [r.team, r.quarter, r.amount])
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Team', 'Quarter', 'Cost'], ...data] }]))
  const pivot = { edit: 'setPivot', at: 'Sheet1!H2', source: 'Sheet1!A1:C61', rows: 'Team', columns: 'Quarter', values: 'Cost' } as const
  value(book.edit([pivot]))
  for (let turn = 0; turn < 24; turn++) {
    const index = draw(records.length), previous = records[index]
    if (previous === undefined) throw new Error('Expected a source row')
    const record = { team: draw(3), quarter: draw(2), amount: draw(100) - 50 }
    records[index] = record
    value(book.edit([{ edit: 'setCells', at: 'Sheet1!A' + (index + 2), values: [[record.team, record.quarter, record.amount]] }]))
    const fresh = workbooks.open(value(book.save()), host())
    expect(value(book.pivots())).toEqual(value(fresh.pivots()))
    const aggregate: 'sum' | 'count' = turn % 2 === 0 ? 'sum' : 'count'
    const change = { edit: 'setPivot' as const, at: pivot.at, aggregate }
    value(book.edit([change]))
    value(fresh.edit([change]))
    const read = (current: typeof book) => value(value(current.range('Sheet1!I4:K7')).read()).cells.map((line) => line.map((c) => c.value))
    const expected = [0, 1, 2, null].map((team) => [0, 1, null].map((quarter) => {
      const selected = records.filter((r) => (team === null || team === r.team) && (quarter === null || quarter === r.quarter))
      return aggregate === 'count' ? selected.length : selected.reduce((sum, r) => sum + r.amount, 0)
    }))
    expect(read(book)).toEqual(expected)
    expect(read(fresh)).toEqual(expected)
    fresh.dispose()
  }
})

it('S11 separates source sheets and follows recalculation, field names and undo', () => {
  const book = workbooks.create('Forecast', host())
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Team', 'Quarter', 'Sales'], ['East', 1, '=F2*2'], ['West', 1, 3]] }, { edit: 'setCells', at: 'Sheet1!F2', values: [[10]] }]))
  const pivot = { edit: 'setPivot', at: 'Sheet1!H2', source: 'Sheet1!A1:C3', rows: 'Team', columns: 'Quarter', values: 'Sales' } as const
  value(book.edit([pivot]))
  const state = () => value(book.pivots())[0]?.state
  expect(state()).toBe('current')
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!F2', values: [[20]] }]))
  expect(state()).toBe('stale')
  value(book.undo())
  expect(state()).toBe('current')
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!C1', values: [['Costs']] }]))
  expect(state()).toBe('stale')
  value(book.undo())
  expect(state()).toBe('current')
  value(book.edit([{ edit: 'addSheet', name: 'Second' }, { edit: 'setCells', at: 'Second!A1', values: [['Team', 'Quarter', 'Sales'], ['East', 1, 18], ['West', 1, 11]] }]))
  value(book.edit([{ ...pivot, at: 'Sheet1!N2', source: 'Second!A1:C3' }]))
  expect(value(book.pivots()).map((p) => p.state)).toEqual(['current', 'current'])
})
