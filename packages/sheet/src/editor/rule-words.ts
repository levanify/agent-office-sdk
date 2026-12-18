import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import type { StoredFormula } from '../model/cell.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Spot } from './states/choosing.ts'

const comparing: Readonly<Record<string, string>> = { between: 'between', notBetween: 'not between', equal: 'equal to', notEqual: 'not equal to', lessThan: 'less than', lessThanOrEqual: 'at most', greaterThan: 'greater than', greaterThanOrEqual: 'at least' }
export function saysFormatRule(book: WorkbookReader, sheet: SheetReader, rule: FormatRule, spot: Spot): string {
  const words = (stored: StoredFormula | undefined): string => (stored === undefined ? '' : writeFormula(loadFormula(stored), { book, sheet, ...spot }).replace(/^=/, '')), [first, second] = rule.formulas, text = `"${rule.text ?? ''}"`
  switch (rule.kind) {
    case 'expression': return `Where ${words(first)} is true`
    case 'cellIs': return `Values ${comparing[rule.compare ?? 'equal'] ?? 'equal to'} ${words(first)}${second === undefined ? '' : ` and ${words(second)}`}`
    case 'top10': return `The ${rule.rank ?? 10}${rule.percent === true ? '%' : ''} ${rule.bottom === true ? 'smallest' : 'largest'} values`
    case 'aboveAverage': return `Values ${rule.below === true ? 'below' : 'above'} the average`
    case 'duplicateValues': return 'Values that appear more than once'
    case 'uniqueValues': return 'Values that appear once'
    case 'containsText': return `Text that has ${text} in it`
    case 'notContainsText': return `Text without ${text}`
    case 'beginsWith': return `Text that begins with ${text}`
    case 'endsWith': return `Text that ends with ${text}`
    case 'containsBlanks': return 'Empty cells'
    case 'notContainsBlanks': return 'Cells that are not empty'
    case 'containsErrors': return 'Errors'
    case 'notContainsErrors': return 'Cells without an error'
    case 'timePeriod': return 'Dates in a period'
    case 'colorScale': return `A scale of ${rule.stops.length} colours`
    case 'dataBar': return 'Bars in the cells'
    case 'iconSet': return 'Icons'
  }
}
