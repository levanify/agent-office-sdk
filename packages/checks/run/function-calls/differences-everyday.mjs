const isError = (value) => typeof value === 'string' && value.startsWith('#')
// Where LibreOffice gives another answer than Excel, for the functions that nearly every model uses.
export const everydayDifferences = [
  { names: ['AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'SUM', 'SUMPRODUCT'], why: 'LibreOffice counts TRUE in a cell or in an array as 1, and drops a cell with an empty text. Excel leaves TRUE out, and counts the empty text in COUNTA', when: (formula) => /C1:C10|T1:T5|T1:T12|T9|O1:O12|\{1,2,"3",TRUE\}/.test(formula) && !/^SUM\(T1:T12\)$/.test(formula) },
  { names: ['AVERAGE', 'MAX', 'SUM'], why: 'Excel reads a number that is typed as a text in the call itself, LibreOffice refuses it', when: (formula, _, they) => formula.includes('(1,2,"3",TRUE)') && they === '#VALUE!' },
  { names: ['SUM'], why: 'Excel passes on the first error it meets, LibreOffice the last', when: (_, we, they) => isError(we) && isError(they) },
  { names: ['ISNUMBER'], why: 'In LibreOffice TRUE is a number', when: (formula) => /T3|TRUE/.test(formula) },
  { names: ['NOT'], why: 'Excel refuses a text that is not TRUE or FALSE', when: (_, we, they) => we === '#VALUE!' && !isError(they) },
  { names: ['MROUND'], why: 'Microsoft documents #NUM! for a number and a multiple of different signs, and 6.0 for MROUND(6.05,0.1)', when: (formula) => formula === 'MROUND(5,-2)' || formula === 'MROUND(6.05,0.1)' },
  { names: ['VLOOKUP'], why: 'Microsoft documents #REF! for a column outside the table. Excel does not find the text "4" among numbers', when: (formula) => /^VLOOKUP\((4,V1:W12,3|"4",.*)\)$/.test(formula) },
  { names: ['OFFSET'], why: 'Microsoft documents #REF! for a place outside the sheet, and takes a height below zero', when: (_, we, they) => they === '#VALUE!' && we !== '#VALUE!' },
  { names: ['CONCATENATE'], why: 'Excel for Mac 16.118 saved the full digits here. LibreOffice uses scientific notation', when: (formula, we, they) => formula === 'CONCATENATE(123456789012345*1000+678)' && we === '123456789012346000' && they === '1.23456789012346E+017' },
  { names: ['CONCATENATE'], why: 'In LibreOffice TRUE is 1 in a text, and a long or very small number is written in another way', when: (formula) => /TRUE|T3|E\+20|1E-10/.test(formula) },
  { names: ['EXACT', 'LEFT', 'RIGHT'], why: 'In LibreOffice TRUE is 1 in a text', when: (formula) => /TRUE|T3/.test(formula) },
  { names: ['MONTH', 'YEAR'], why: 'Day 0 is in January 1900 in Excel, and in December 1899 in LibreOffice', when: (formula) => /\((0|T4)\)/.test(formula) },
]
