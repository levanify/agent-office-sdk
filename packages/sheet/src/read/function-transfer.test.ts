import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { readSheet } from './read-workbook.ts'
import { namedFunctions } from './named-functions.ts'

function source() {
  const book = writtenWorkbook({
    sheets: { Sheet1: {}, Rates: { B2: 4 }, Vault: { C3: 9 } },
    names: {
      Allowance: '=LAMBDA(x,x+Rates!$B$2+LEN("Rates!$B$2"))',
      SecretRate: '=101',
      WithRate: '=LAMBDA(x,x+SecretRate)',
      Dependent: '=LAMBDA(x,WithRate(x))',
      IndirectRate: '=LAMBDA(x,x+INDIRECT("Vault!C3"))',
      HiddenRate: '=LAMBDA(x,x+Vault!C3)',
      Factorial: '=LAMBDA(n,IF(n>1,n*Factorial(n-1),1))',
    },
  })
  const hidden = book.sheetNamed('Vault')
  if (!hidden) throw new Error('No hidden source')
  hidden.show('veryHidden')
  book.putNames(book.names.map((n) => (n.name === 'SecretRate' ? { ...n, hidden: true } : n)))
  return book
}
it('N05 S10 separates direct sheet references from identical words inside a portable function [cap:SH-44]', () => {
  const book = source()
  for (const role of ['viewer', 'commenter', 'editor', 'owner'] as const) {
    const result = readSheet(book, { what: 'outline', place: undefined, after: undefined, limit: 100, role })
    if (isRefusal(result)) throw new Error(result.message)
    const rows = result.outline ?? []
    expect(rows.find((r) => r.place === 'Allowance')).toHaveProperty('namedFunction', {
      name: 'Allowance',
      parameters: ['x'],
      parts: ['LAMBDA(x,x+', { sheet: 'Rates', address: '$B$2' }, '+LEN("Rates!$B$2"))'],
    })
    expect(rows.find((r) => r.place === 'Factorial')).toHaveProperty('namedFunction.parameters', ['n'])
  }
})
it('N05 S10 excludes hidden, indirect and destination-dependent function bodies from portable views [cap:SH-44]', () => {
  const book = source()
  for (const role of ['viewer', 'commenter', 'editor', 'owner'] as const) {
    const result = readSheet(book, { what: 'outline', place: undefined, after: undefined, limit: 100, role })
    if (isRefusal(result)) throw new Error(result.message)
    const rows = result.outline ?? []
    expect(rows.some((row) => row.place === 'SecretRate')).toBe(false)
    for (const name of ['WithRate', 'Dependent', 'IndirectRate', 'HiddenRate']) {
      const row = rows.find((r) => r.place === name)
      expect(row).toBeDefined()
      expect(row).not.toHaveProperty('namedFunction')
      expect(row?.title).not.toMatch(/SecretRate|WithRate\(|Vault|LAMBDA\(/i)
    }
  }
  expect(namedFunctions(book).map((n) => n.name)).toEqual(['Allowance', 'Factorial'])
})
