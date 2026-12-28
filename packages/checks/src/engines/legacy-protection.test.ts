import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { host } from '../../factory/native/specimen.ts'
import { binaryFixture } from './binary-fixture.ts'
import { legacyFixture, wornName } from './legacy-fixture.ts'

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
const opened = (bytes: Uint8Array, name: string) => value(workbooks.importOffice(bytes, name, host()))
const partOf = (bytes: Uint8Array, name: string): string =>
  new TextDecoder().decode(OfficePackage.open(bytes).bytes(name))
const locks = (bytes: Uint8Array): Readonly<Record<string, string>> =>
  Object.fromEntries(
    [
      ...(/<sheetProtection ([^>]*)\/>/.exec(partOf(bytes, 'xl/worksheets/sheet1.xml'))?.[1] ?? '').matchAll(
        /(\w+)="([^"]*)"/g,
      ),
    ].map(([, name = '', its = '']) => [name, its]),
  )
it('F04 keeps the lock, its password and what stays allowed of an XLS sheet [cap:SH-74]', () => {
  const book = opened(legacyFixture('protected'), 'Guarded.xls')
  try {
    expect(value(book.exportOffice()).bytes).toSatisfy((bytes: Uint8Array) => {
      expect(locks(bytes)).toEqual({
        password: 'CA7F',
        sheet: '1',
        objects: '1',
        formatCells: '0',
        selectLockedCells: '1',
      })
      expect(partOf(bytes, 'xl/workbook.xml')).toMatch(/<workbookProtection[^>]*lockStructure="1"/)
      return true
    })
    expect(book.edit([{ edit: 'addSheet', name: 'More' }])).toHaveProperty('refused', 'not_allowed')
    expect(book.edit([{ edit: 'protectSheet', sheet: 'Plan', on: false }])).toHaveProperty('refused')
  } finally {
    book.dispose()
  }
})
it('F04 keeps the lock, its password and what stays allowed of an XLSB sheet [cap:SH-78]', () => {
  const book = opened(binaryFixture('protected'), 'Guarded.xlsb')
  try {
    expect(locks(value(book.exportOffice()).bytes)).toEqual({
      password: 'CA7F',
      sheet: '1',
      objects: '1',
      scenarios: '1',
      sort: '0',
    })
  } finally {
    book.dispose()
  }
})
it('F01 opens an XLS file with a long name, a broken format, a number that is none and a chain that runs on [cap:SH-74]', () => {
  const book = opened(legacyFixture('worn'), 'Old.xls'),
    name = wornName.slice(0, 31)
  try {
    const { cells } = value(value(book.range(`'${name}'!A1:C1`)).read())
    expect(cells[0]?.map((cell) => cell.error ?? cell.value)).toEqual(['#NUM!', 4, 1.25])
  } finally {
    book.dispose()
  }
})
function lastOfMany(ending: 'Xls' | 'Xlsb'): unknown {
  const book = workbooks.create('Large', host()),
    values = Array.from({ length: 21_000 }, (_, row) => Array.from({ length: 10 }, (__, column) => row * 10 + column))
  try {
    value(book.edit([{ edit: 'addSheet', name: 'Data' }]))
    for (let at = 0; at < values.length; at += 1_000)
      value(book.edit([{ edit: 'setCells', at: `Data!A${at + 1}`, values: values.slice(at, at + 1_000) }]))
    const again = opened(
      value(ending === 'Xls' ? book.exportXls() : book.exportXlsb()).bytes,
      'Large.' + ending.toLowerCase(),
    )
    try {
      return value(value(again.range('Data!J21000')).read()).cells[0]?.[0]?.value
    } finally {
      again.dispose()
    }
  } finally {
    book.dispose()
  }
}
it('F01 writes and reads an XLS file with more than 200,000 cells [cap:SH-74]', () => {
  expect(lastOfMany('Xls')).toBe(209_999)
})
it('F01 writes and reads an XLSB file with more than 200,000 cells [cap:SH-78]', () => {
  expect(lastOfMany('Xlsb')).toBe(209_999)
})
