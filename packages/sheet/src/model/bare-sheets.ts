import type { Sheet } from './workbook.ts'

const isBare = ({ filledRows, parts, rows, columns }: Sheet): boolean =>
  [...filledRows].length === 0 &&
  parts.tables.length === 0 &&
  parts.oldFormulaRules !== true &&
  rows.untouched &&
  columns.untouched
export const isOnlyLonger = (before: readonly Sheet[], next: readonly Sheet[]): boolean =>
  before.length > 0 &&
  next.length > before.length &&
  next.every((s, i) => (i < before.length ? s === before[i] : isBare(s)))
