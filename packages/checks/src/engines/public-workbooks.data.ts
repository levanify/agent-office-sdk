import type { Explained } from './public-workbooks.ts'

const inOldFiles: readonly Explained[] = [
  { file: '44861.xls', formula: /./, why: 'Its data cells were filled after Excel saved it, so the results in it are old' },
  { file: 'StringContinueRecords.xls', formula: /./, why: 'A French Excel saved it. CELL("adresse") is French' },
  { file: '61116.xls', formula: /^A\+B$/, why: 'The names are labels of columns, which Excel stopped reading with Excel 2007' },
  { file: '57003-FixedFunctionTestCaseData.xls', formula: /^FIXED\(/, why: 'A German Excel saved it, where the comma stands before decimals' },
  { file: '29982.xls', formula: /^(?:\(SUM\(C10:C257\)\)|L2\/L3|SUM\(I\d+:I\d+\)\/COUNTIF)/, why: 'Column I goes by today\'s month' },
  { file: 'external_name.xls', formula: /^IF\(SUM\(/, why: 'The sum is 100 up to the 14th digit, and LibreOffice keeps 15 digits of each input when it converts the file' },
  { file: 'IrrNpvTestCaseData.xls', formula: /^NPV\(/, why: 'The answer is zero except for what rounding leaves, and LibreOffice keeps 15 digits of the rate' },
  { file: 'countifExamples.xls', formula: /^COUNTIF\(/, why: 'LibreOffice loses the empty texts in the cells that are counted' },
  { file: 'ErrPtg.xls', formula: /./, why: 'LibreOffice writes another formula for the broken reference' },
  { file: '30978-deleted.xls', formula: /./, why: 'LibreOffice writes another formula for the broken reference' },
  { file: 'IfFunctionTestCaseData.xls', formula: /^IF\([^,]+,,1\)$/, why: 'Open: Excel saved #VALUE! for a choice that is left out, and Microsoft documents 0' },
  { file: 'IndexFunctionTestCaseData.xls', formula: /^INDEX\(threeByThree,E\d+\)$/, why: 'Open: one index into a block of rows and columns gives #REF! in Excel, and #VALUE! here' },
  { file: 'LookupFunctionsTestCaseData.xls', formula: /^[VH]LOOKUP\(/, why: 'Open: which error Excel gives for a column number, or a choice of exact, that is a text. With an error in the table we keep the saved result' },
  { file: 'TwoOperandNumericFunctionTestCaseData.xls', formula: /^(?:E9:E16\+E9:E16|C3-B9)$/, why: 'Not worked out, and the reply says so: a range where one number belongs' },
  { file: 'XRefCalc.xls', formula: /Markup_Cost$/, why: 'The name stands in another workbook' },
  { file: 'Basic_Expense_Template_2011.xls', formula: /^EXPENSES!I6$/, why: 'It shows today\'s date' },
  { file: 'testRVA.xls', formula: /^(?:VLOOKUP\(1,PI\(\),1\)|MODE\(|AVERAGE\(G34:G41\)$)/, why: 'Open: VLOOKUP in one number, and for a list of keys' },
  { file: '31749.xls', formula: /./, why: 'Open: which of two errors a sum shows' },
]
export const explained: readonly Explained[] = [
  ...inOldFiles,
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
  ['clusterfuzz-testcase-minimized-POIXSSFFuzzer-5937385319563264.xlsx', 'A program for finding faults made it. It has a cell in row 231,999,999,999,940'],
])
