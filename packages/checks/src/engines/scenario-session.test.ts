import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const base = () => {
  let count = 0
  const host = { context: () => ({ now: '2026-12-19T00:00:00.000Z', author: 'owner', ids: { next: () => 'case' + ++count }, linked: () => undefined, upload: () => undefined }) }
  const book = workbooks.create('Plan', host)
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[12], [3], ['=A1*A2+1']] }]))
  return { book, host }
}
const target = { edit: 'setScenario', sheet: 'Sheet1', name: 'Base' } as const
const capture = { ...target, action: 'capture' as const, inputs: ['Sheet1!A1', 'Sheet1!A2'] }
const restore = { ...target, action: 'restore' as const }
it('S15 compares a two-variable grid with direct calculation and restores a scenario without disturbing the grid', () => {
  const { book, host } = base()
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!C1', values: [['=A3', 1, 2], [100], [200]] }]))
  success(book.edit([{ edit: 'setSensitivityTable', range: 'Sheet1!C1:E3', rowInput: 'Sheet1!A2', columnInput: 'Sheet1!A1' }]))
  const values = (at: string) => success(success(book.range(at)).read()).cells.map((line) => line.map((c) => c.value))
  const expected = [100, 200].map((price) => [1, 2].map((units) => price * units + 1))
  expect(values('Sheet1!D2:E3')).toEqual(expected)
  expect(values('Sheet1!A1:A3')).toEqual([[12], [3], [37]])
  success(book.edit([capture]))
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[22], [5]] }]))
  success(book.edit([{ ...capture, name: 'Growth' }]))
  expect(success(book.scenarios())).toMatchObject([{ name: 'Base', inputs: [{ at: 'Sheet1!A1', saved: 12, current: 22 }, { saved: 3, current: 5 }] }, { name: 'Growth' }])
  success(book.edit([restore]))
  expect(values('Sheet1!A1:A3')).toEqual([[12], [3], [37]])
  expect(values('Sheet1!D2:E3')).toEqual(expected)
  success(book.undo())
  expect(values('Sheet1!A1:A3')).toEqual([[22], [5], [111]])
  const copy = workbooks.open(success(book.save()), host)
  success(copy.edit([restore]))
  expect(success(success(copy.range('Sheet1!A3')).read()).cells[0]?.[0]?.value).toBe(37)
  success(copy.edit([{ ...target, action: 'remove' }]))
  expect(success(copy.scenarios())).toHaveLength(1)
  success(copy.undo())
  expect(success(copy.scenarios())).toHaveLength(2)
  copy.dispose()
  book.dispose()
})
it('S15 follows moved inputs, refuses duplicate and missing inputs and never replaces a formula', () => {
  const { book } = base()
  expect(book.edit([{ ...capture, inputs: ['Sheet1!A1', 'Sheet1!A1'] }])).toMatchObject({ refused: 'invalid' })
  expect(book.edit([{ ...capture, inputs: ['Sheet1!A3'] }])).toMatchObject({ refused: 'invalid' })
  success(book.edit([capture]))
  expect(book.edit([{ ...capture, name: 'base' }])).toMatchObject({ refused: 'invalid' })
  success(book.edit([{ edit: 'insertRows', before: 'Sheet1!1', count: 1 }]))
  expect(success(book.scenarios())[0]?.inputs[0]?.at).toBe('Sheet1!A2')
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[60], ['=10+1']] }]))
  expect(book.edit([restore])).toMatchObject({ refused: 'invalid' })
  expect(success(success(book.range('Sheet1!A2')).read()).cells[0]?.[0]?.value).toBe(60)
  success(book.edit([{ edit: 'deleteRows', rows: 'Sheet1!3:3' }]))
  expect(book.edit([restore])).toMatchObject({ refused: 'deleted' })
  success(book.edit([{ ...target, action: 'remove' }]))
  expect(success(book.scenarios())).toEqual([])
  book.dispose()
})
it('S15 saves native numeric scenarios, remaps inputs after a row insert and omits earlier values in a static copy', () => {
  const { book, host } = base()
  success(book.edit([capture]))
  success(book.edit([{ edit: 'insertRows', before: 'Sheet1!1', count: 1 }]))
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [[80], [7]] }]))
  const bytes = success(book.exportOffice()).bytes
  const xml = (data: Uint8Array) => {
    const pack = OfficePackage.open(data)
    const sheets = pack.paths.filter((path) => /^xl\/worksheets\/[^/]+\.xml$/.test(path))
    expect(sheets).toHaveLength(1)
    const text = pack.text(sheets[0] ?? '')
    expect(text).toContain('<worksheet')
    return text
  }
  expect(xml(bytes)).toContain('<inputCells r="A2" val="12"')
  expect(xml(success(book.exportOffice('numbers')).bytes)).not.toContain('<scenarios')
  const copy = success(workbooks.importOffice(bytes, 'Plan.xlsx', host))
  expect(success(copy.scenarios())[0]?.inputs[0]).toMatchObject({ saved: 12, current: 80 })
  success(copy.edit([restore]))
  expect(success(success(copy.range('Sheet1!A4')).read()).cells[0]?.[0]?.value).toBe(37)
  success(copy.edit([{ ...target, action: 'remove' }]))
  expect(xml(success(copy.exportOffice()).bytes)).not.toContain('<scenarios')
  book.dispose()
  copy.dispose()
})
it('S15 preserves foreign scenario details without replacing them, including after an unrelated edit', () => {
  const { book, host } = base()
  success(book.edit([capture]))
  const pack = OfficePackage.open(success(book.exportOffice()).bytes)
  const path = 'xl/worksheets/sheet1.xml'
  const before = pack.text(path)?.replace('<scenario name=', '<scenario comment="From the finance team" name=')
  expect(before).toContain('From the finance team')
  pack.setBytes(path, new TextEncoder().encode(before))
  const copy = success(workbooks.importOffice(pack.save(1), 'Original.xlsx', host))
  expect(success(copy.scenarios())).toEqual([])
  expect(copy.edit([capture])).toMatchObject({ refused: 'unsupported' })
  expect(copy.edit([{ edit: 'insertRows', before: 'Sheet1!1', count: 1 }])).toMatchObject({ refused: 'unsupported' })
  success(copy.edit([{ edit: 'setCells', at: 'Sheet1!F9', values: [[7]] }]))
  expect(OfficePackage.open(success(copy.exportOffice()).bytes).text(path)).toContain('From the finance team')
  copy.dispose()
  book.dispose()
})
it('S15 invalidates a two-variable grid and its dependent report when an input column is deleted', () => {
  const { book } = base()
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!B1', values: [[4, '=A1*B1', null, '=C1', 10, 20], [null, null, null, 3], [null, null, null, 4]] }]))
  success(book.edit([{ edit: 'setSensitivityTable', range: 'Sheet1!E1:G3', rowInput: 'Sheet1!B1', columnInput: 'Sheet1!A1' }, { edit: 'setCells', at: 'Sheet1!J1', values: [['=SUM(F2:G3)']] }]))
  const result = (at: string) => success(success(book.range(at)).read()).cells[0]?.[0]
  expect(result('Sheet1!J1')?.value).toBe(210)
  success(book.edit([{ edit: 'deleteColumns', columns: 'Sheet1!B:B' }]))
  expect(result('Sheet1!D1')?.error).toBe('#REF!')
  expect(result('Sheet1!E2')).toEqual({ state: 'out_of_date', lastKnown: 30, formula: '=TABLE(#REF!,A1)' })
  expect(result('Sheet1!I1')).toEqual({ state: 'out_of_date', lastKnown: 210, formula: '=SUM(E2:F3)' })
  success(book.undo())
  expect(result('Sheet1!J1')?.value).toBe(210)
  book.dispose()
})
it('N12 keeps an accepted payment solve on export and preserves the prior input after a refused solve and undo', () => {
  const { book, host } = base()
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1200, '=PMT(0,12,-A1)']] }]))
  const seek = { edit: 'goalSeek', input: 'Sheet1!A1', result: 'Sheet1!B1', wanted: 175, from: 0, to: 3000, close: 1e-9, tries: 80 } as const
  const payment = (file: typeof book) => success(success(file.range('Sheet1!A1:B1')).read()).cells[0]?.map((cell) => cell.value)
  success(book.edit([seek]))
  expect(payment(book)).toEqual([expect.closeTo(2100, 6), expect.closeTo(175, 8)])
  expect(book.edit([{ ...seek, wanted: 300 }])).toMatchObject({ refused: 'not_found' })
  const copy = success(workbooks.importOffice(success(book.exportOffice()).bytes, 'Loan.xlsx', host))
  expect(payment(copy)).toEqual(payment(book))
  success(book.undo())
  expect(payment(book)).toEqual([1200, 100])
  copy.dispose()
  book.dispose()
})
