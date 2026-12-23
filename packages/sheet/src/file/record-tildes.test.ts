import { expect, it } from 'vitest'
import { worked, WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { faultsIn, opened, valueAt, written } from './made-file.ts'

const patterns: readonly (readonly [string, string | number, string | number, string | number])[] = [
  ['=cap~~', '#VALUE!', 107, 107],
  ['cap~~', '#VALUE!', 107, '#NUM!'],
  ['=cap~', 102, 102, 102],
  ['cap~', 102, '#NUM!', '#NUM!'],
  ['=cap~~~~', '#VALUE!', '#VALUE!', 117],
  ['cap~~~~', '#VALUE!', '#VALUE!', 117],
  ['=cap~?', 103, 103, 103],
  ['=cap~*', 104, 104, 104],
  ['=cap?', '#NUM!', '#NUM!', '#NUM!'],
  ['=cap*', '#NUM!', '#NUM!', '#NUM!'],
  ['=cap~~?', '#VALUE!', 107, '#NUM!'],
  ['=cap~~*', 102, '#NUM!', '#NUM!'],
  ['=cap~a', '#VALUE!', '#VALUE!', 108],
  ['=c~~ap', '#VALUE!', '#VALUE!', 110],
  ['=cap~~~', '#VALUE!', '#VALUE!', 116],
  ['=cap~~~?', '#VALUE!', '#VALUE!', 111],
  ['=cap~~~*', '#VALUE!', '#VALUE!', 112],
  ['=plain', 105, 105, 105],
  ['pla', 105, 105, 105],
  ['=cap', '#VALUE!', '#VALUE!', 113],
  ['=cap~~~~~~', '#VALUE!', '#VALUE!', '#VALUE!'],
  ['=cap~~~~~~~~', '#VALUE!', '#VALUE!', '#VALUE!'],
  ['=c~ap', '#VALUE!', '#VALUE!', 109],
  ['=cap~~a', '#VALUE!', '#VALUE!', '#VALUE!'],
  ['cap~~a', '#VALUE!', '#VALUE!', '#VALUE!'],
  ['=cap~~~~a', '#VALUE!', '#VALUE!', '#VALUE!'],
  ['cap~?', 103, 103, 103],
  ['cap~*', 104, 104, 104],
]

it('N05 matches DGET database text and formula criteria displayed in Excel [cap:FN-DGET]', () => {
  const cells: Record<string, string | number | boolean> = {
    A1: 'Result',
    B1: 'Style',
    C1: 'Age',
    D1: 'Glasses',
    E1: 'Size',
    N1: '=12*13',
  }
  const styles = [
    'cap~',
    'cap?',
    'cap*',
    'plain',
    'other',
    'cap~~',
    'cap~a',
    'c~ap',
    'c~~ap',
    'cap~?',
    'cap~*',
    'cap',
    'capa',
    'cap~alpha',
    'cap~~~',
    'cap~~~~',
  ]
  for (const [index, text] of styles.entries()) {
    const row = index + 2
    cells['A' + row] = row + 100
    cells['B' + row] = text
    cells['C' + row] = [6, 7, 8, 32, 62][index] ?? 15
    cells['D' + row] = index === 4
    cells['E' + row] = [45, 'unknown', 47, 70, 65][index] ?? 28
  }
  for (const [index, [criterion]] of patterns.entries()) {
    const row = index * 2 + 1
    cells['G' + row] = 'Style'
    cells['G' + (row + 1)] = '="' + criterion + '"'
    for (const [column, end] of Object.entries({ H: 6, I: 7, J: 17 })) {
      cells[column + row] = '=DGET(A1:E' + end + ',1,G' + row + ':G' + (row + 1) + ')'
    }
  }
  const formulas = ['=Glasses=TRUE', '=Age<7', '=Size/7=10', '=D2=TRUE', '=C2<7', '=E2/7=10']
  for (const [index, formula] of formulas.entries()) {
    const row = index * 2 + 1
    cells['K' + row] = 'Formula'
    cells['K' + (row + 1)] = formula
    cells['L' + row] = '=DGET(A1:E6,1,K' + row + ':K' + (row + 1) + ')'
  }
  const book = worked(cells)
  expect(book.values('L1', 'L3', 'L5', 'L7', 'L9', 'L11', 'N1')).toEqual([106, 102, 105, 106, 102, 105, 156])
  for (const [index, [criterion, ...expected]] of patterns.entries()) {
    const row = index * 2 + 1
    expect(book.values('H' + row, 'I' + row, 'J' + row), criterion).toEqual(expected)
  }
})

it('N05 recalculates literal tilde criteria across edits and saved DGET caches [cap:FN-DGET]', () => {
  const first = worked({
    A1: 'Tag',
    B1: 'Value',
    A2: 'oak~',
    B2: 11,
    A3: 'oak~~',
    B3: 29,
    A4: 'Oak~~Hill',
    B4: 37,
    D1: 'Tag',
    D2: '="=OAK~~"',
    E1: '=DGET(A1:B4,2,D1:D2)',
    E2: '=DGET(A1:B2,2,D1:D2)',
  })
  const copy = (file: WorkedWorkbook, expected: number) => {
    const { bytes } = written(file.book)
    expect(faultsIn(bytes)).toEqual([])
    const book = opened(bytes)
    expect(valueAt(book, 'E1')).toBe(expected)
    return new WorkedWorkbook(book)
  }
  expect(first.values('E1', 'E2')).toEqual([29, '#VALUE!'])
  const next = copy(first, 29)
  next.type({ D2: 'oak~~' })
  expect(next.value('E1')).toBe('#NUM!')
  next.type({ A3: 'plain' })
  expect(next.value('E1')).toBe(37)
  const last = copy(next, 37)
  last.type({ D2: '="=oak~"' })
  expect(last.values('E1', 'E2')).toEqual([11, 11])
})

it('N05 preserves escaped wildcards and non-database criteria beside DGET [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'Tag',
    B1: 'Value',
    A2: 'oak~',
    B2: 11,
    A3: 'oak~~',
    B3: 29,
    A4: 'oak?',
    B4: 37,
    A5: 'oak*',
    B5: 45,
    D1: 'Tag',
    D2: '="=oak~?"',
    E1: 'Tag',
    E2: '="=oak~*"',
    F1: 'Tag',
    F2: '="=oak~~?"',
    G1: '=DGET(A1:B5,2,D1:D2)',
    G2: '=DGET(A1:B5,2,E1:E2)',
    G3: '=DGET(A1:B5,2,F1:F2)',
    H1: '=COUNTIF(A2:A2,"=oak~~")',
    H2: '=SUMIF(A2:A5,"=oak~~",B2:B5)',
    H3: '=SEARCH("oak~~",A2)',
  })
  expect(book.values('G1', 'G2', 'G3', 'H1', 'H2', 'H3')).toEqual([37, 45, 29, 1, 11, 1])
})
