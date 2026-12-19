import type { Explained } from './public-workbooks.ts'

export const explained: readonly Explained[] = [
  { file: '47804.xlsx', formula: /^CELL\("width"/, why: 'The width of an empty column follows the digits of Verdana on the Mac that saved it' },
  { file: '61495-test.xlsm', formula: /TEXT\(TEST!A[12],"00[.,]00"\)/, why: 'A German Excel saved it, where the comma stands before the decimals of a number format and the point between thousands' },
  { file: 'FormulaEvalTestData_Copy.xlsx', formula: /^ADDRESS\(2,3,3,TRUE,"\[Book1\]Sheet1"\)$/, why: 'Excel 2007 left out the quotes that Microsoft documents and Excel writes now' },
  { file: 'FormulaEvalTestData_Copy.xlsx', formula: /^FV\(B20,C20,D20,E20,F20\)$/, why: 'Two numbers of 13 digits are taken from each other, and the last digits that stay depend on the order of the steps' },
  { file: 'clone_sheet.xlsx', formula: /-\(-\d+,\d+\)$/, why: 'The file was not written by Excel, and holds a comma in place of a decimal point' },
  { file: '00D4EE78301DA16F3BF92631CA9B68E6.xlsx', formula: /G[23]/, why: 'G2 adds 1 to itself at every calculation, and G3 and G4 follow it' },
]
export const notOpened: ReadonlyMap<string, string> = new Map([
  ['54764.xlsx', 'It holds definitions that grow without end, to attack the program that opens it'], ['54764-2.xlsx', 'It holds definitions that grow without end, to attack the program that opens it'],
  ['sample-beta.xlsx', 'It was written by a test version of Excel 2007'],
])
