interface ExcelCounts {
  readonly least?: number
  readonly most?: number
  readonly step?: number
  readonly also?: number
}
export const excelCounts: ReadonlyMap<string, ExcelCounts> = new Map([
  ['ACCRINT', { least: 6 }],
  ['ACCRINTM', { least: 4 }],
  ['BYCOL', { least: 1 }],
  ['BYROW', { least: 1 }],
  ['GETPIVOTDATA', { also: 3 }],
  ['INDEX', { least: 2 }],
  ['LAMBDA', { least: 1, most: 254 }],
  ['LET', { least: 2, most: 254 }],
  ['NPV', { least: 2 }],
  ['PROB', { least: 3 }],
  ['SORTBY', { least: 3, step: 2, also: 2 }],
])
