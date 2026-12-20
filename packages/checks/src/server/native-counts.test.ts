import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { nativeCounts } from './native-counts.data.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('N05 reproduces all 288 saved Excel counts before and after XLSX reopen [cap:FN-COMBIN] [cap:FN-COMBINA] [cap:FN-FACT] [cap:FN-FACTDOUBLE] [cap:FN-PERMUT] [cap:FN-PERMUTATIONA]', () => {
  const host = { context: shelfContext }, source = workbooks.create('Counts', host)
  const compare = (book: typeof source, phase: string) => {
    const { cells } = accepted(accepted(book.range('Sheet1!A1:A288')).read())
    for (const [index, [at, formula, expected]] of nativeCounts.entries()) {
      const cell = cells[index]?.[0]
      expect.soft(cell?.error ?? cell?.value, phase + ' ' + at + ' ' + formula).toBe(expected)
    }
  }
  try {
    expect(nativeCounts).toHaveLength(288)
    accepted(source.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: nativeCounts.map(([, formula]) => [formula]) }]))
    compare(source, 'calculated')
    const copy = accepted(workbooks.importOffice(accepted(source.exportOffice()).bytes, 'Counts.xlsx', host))
    try { compare(copy, 'reopened') } finally { copy.dispose() }
  } finally { source.dispose() }
})
