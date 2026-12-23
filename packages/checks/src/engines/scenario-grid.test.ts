import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('S15 S21 preserves a two-input grid and both named cases across XLSX and excludes cases from a numbers-only copy [cap:SH-62] [cap:CMD-SPREADSHEET-SET-SCENARIO] [cap:CMD-SPREADSHEET-SET-SENSITIVITY-TABLE]', () => {
  const context = shelfContext()
  const host = { context: () => context }
  const book = workbooks.create('Prices', host)
  const capture = {
    edit: 'setScenario',
    sheet: 'Sheet1',
    action: 'capture',
    name: 'Base',
    inputs: ['Sheet1!A1', 'Sheet1!A2'],
  } satisfies WorkbookEdit
  const restore = { edit: 'setScenario', sheet: 'Sheet1', action: 'restore', name: 'Base' } satisfies WorkbookEdit
  const table = {
    edit: 'setSensitivityTable',
    range: 'Sheet1!C1:E3',
    rowInput: 'Sheet1!A2',
    columnInput: 'Sheet1!A1',
  } satisfies WorkbookEdit
  const inspect = (file: typeof book, range: string) =>
    accepted(accepted(file.range('Sheet1!' + range)).read()).cells.map((line) => line.map((cell) => cell.value))
  try {
    accepted(
      book.edit([
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            [12, null, '=A3', 1, 2],
            [3, null, 100],
            ['=A1*A2+1', null, 200],
          ],
        },
        capture,
        table,
      ]),
    )
    const direct = [100, 200].map((price) => [1, 2].map((units) => price * units + 1))
    expect(inspect(book, 'D2:E3')).toEqual(direct)
    expect(inspect(book, 'A1:A3')).toEqual([[12], [3], [37]])
    accepted(
      book.edit([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[22], [5]] },
        { ...capture, name: 'Growth' },
      ]),
    )
    const full = accepted(book.exportOffice()).bytes
    const plain = accepted(book.exportOffice('numbers')).bytes
    const xml = (bytes: Uint8Array) => {
      const pack = OfficePackage.open(bytes)
      const sheets = pack.paths.filter((path) => /^xl\/worksheets\/[^/]+\.xml$/.test(path))
      expect(sheets).toHaveLength(1)
      const text = pack.text(sheets[0] ?? '')
      expect(text).toContain('<worksheet')
      return text
    }
    expect(xml(full)).toContain('t="dataTable"')
    expect(xml(full)).toContain('name="Base"')
    expect(xml(full)).toContain('name="Growth"')
    expect(xml(plain)).not.toContain('<scenarios')
    expect(xml(plain)).not.toContain('t="dataTable"')
    const copy = accepted(workbooks.importOffice(full, 'Prices.xlsx', host))
    try {
      expect(accepted(copy.scenarios()).map(({ name }) => name)).toEqual(['Base', 'Growth'])
      accepted(copy.edit([restore]))
      expect(inspect(copy, 'A1:A3')).toEqual([[12], [3], [37]])
      expect(inspect(copy, 'D2:E3')).toEqual(direct)
      accepted(copy.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [[4]] }]))
      expect(inspect(copy, 'D2:E3')).toEqual([
        [401, 201],
        [801, 401],
      ])
      accepted(copy.edit([{ ...restore, name: 'Growth' }]))
      expect(inspect(copy, 'A1:A3')).toEqual([[22], [5], [111]])
      accepted(copy.undo())
      expect(inspect(copy, 'A1:A3')).toEqual([[12], [3], [37]])
      accepted(copy.redo())
      expect(inspect(copy, 'A1:A3')).toEqual([[22], [5], [111]])
    } finally {
      copy.dispose()
    }
    const saved = accepted(book.save())
    expect(
      book.edit([{ ...capture, name: 'Too many', inputs: Array.from({ length: 33 }, (_, i) => 'Sheet1!G' + (i + 1)) }]),
    ).toHaveProperty('refused', 'invalid')
    expect(book.save()).toEqual(saved)
  } finally {
    book.dispose()
  }
})
