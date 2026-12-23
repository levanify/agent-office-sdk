import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('N09 keeps a recoverable numerical error across XLSX edits [cap:WORK-F1]', () => {
  const host = { context: shelfContext },
    source = workbooks.create('Limits', host)
  try {
    accepted(accepted(source.range('Sheet1!A1:C1')).set([[5, '=IFERROR(1/10^309,A1)', '=1/10^309']]))
    const bytes = accepted(source.exportOffice()).bytes
    const copy = accepted(workbooks.importOffice(bytes, 'Limits.xlsx', host))
    try {
      const read = () =>
        accepted(accepted(copy.range('Sheet1!B1:C1')).read()).cells[0]?.map((cell) => cell.error ?? cell.value)
      expect(read()).toEqual([5, '#NUM!'])
      accepted(accepted(copy.range('Sheet1!A1')).set([[7]]))
      expect(read()).toEqual([7, '#NUM!'])
      accepted(copy.undo())
      expect(read()).toEqual([5, '#NUM!'])
      accepted(copy.redo())
      expect(read()).toEqual([7, '#NUM!'])
      expect(accepted(accepted(source.range('Sheet1!B1')).read()).cells[0]?.[0]?.value).toBe(5)
    } finally {
      copy.dispose()
    }
  } finally {
    source.dispose()
  }
})
it('N09 refuses a new formula with a number that Excel cannot load [cap:WORK-F1]', () => {
  const source = workbooks.create('Limits', { context: shelfContext })
  try {
    const answer = accepted(source.range('Sheet1!A1')).set([['=1/1E999']])
    expect(isRefusal(answer) ? answer.message : 'taken').toContain('Excel takes no number above 9.99999999999999e+307')
    expect(accepted(accepted(source.range('Sheet1!A1')).read()).cells[0]?.[0]?.value ?? null).toBeNull()
  } finally {
    source.dispose()
  }
})
