import { expect, it } from 'vitest'
import { worked, WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { faultsIn, formulaAt, opened, partIn, valueAt, written } from './made-file.ts'

it('N05 N09 keeps calculation errors from text joins distinct from value and spill errors in XLSX [cap:FN-CONCAT] [cap:FN-TEXTJOIN] [cap:XLSX-SPILL-ERROR]', () => {
  const original = worked({
    A1: '=CONCAT("x",FILTER({1,2},{FALSE,FALSE}))',
    B1: '=TEXTJOIN(",",TRUE,A1,"b")',
    C1: '=ERROR.TYPE(A1)',
    D1: '=SEQUENCE(2)',
    D2: 8,
    E1: '=REPT("x",32768)',
    F1: '=FILTER({1,2},{FALSE,FALSE})',
  })
  const cells = ['A1', 'B1', 'C1', 'D1', 'E1', 'F1']
  const saved = written(original.book).bytes
  const next = opened(saved)
  expect(original.values(...cells)).toEqual(['#CALC!', '#CALC!', 14, '#SPILL!', '#VALUE!', '#CALC!'])
  expect(valueAt(next, 'A1')).toEqual({ error: '#CALC!' })
  expect(faultsIn(saved)).toEqual([])
  for (const at of cells) {
    expect(valueAt(next, at)).toEqual(valueAt(original.book, at))
    expect(formulaAt(next, at)).toEqual(formulaAt(original.book, at))
  }
  const rich = 'xl/richData/rdrichvalue.xml'
  expect(partIn(saved, rich)).toContain('count="2"')
  const values = opened(written(original.book, 'numbers').bytes)
  expect(valueAt(values, 'B1')).toEqual({ error: '#CALC!' })
  expect(formulaAt(values, 'B1')).toBeUndefined()
  const edited = new WorkedWorkbook(next)
  edited.type({ A1: '=CONCAT("x",FILTER({1,2},{TRUE,FALSE}))', D2: undefined, G1: '=TEXTJOIN(",",TRUE,F1,"z")' })
  expect(edited.values('A1', 'B1', 'C1', 'D1', 'D2', 'G1')).toEqual(['x1', 'x1,b', '#N/A', 1, 2, '#CALC!'])
  const again = written(edited.book).bytes
  expect(faultsIn(again)).toEqual([])
  expect(partIn(again, rich)).toBe(partIn(saved, rich))
  const final = opened(again)
  expect(valueAt(final, 'G1')).toEqual({ error: '#CALC!' })
  expect(valueAt(final, 'A1')).toBe('x1')
  expect(valueAt(final, 'B1')).toBe('x1,b')
})
