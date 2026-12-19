import { columnLetters, quotedSheet } from '../../model/address.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

const codes: ReadonlyMap<string, string> = new Map([
  ['General', 'G'], ['0', 'F0'], ['#,##0', ',0'], ['0.00', 'F2'], ['#,##0.00', ',2'], ['0%', 'P0'], ['0.00%', 'P2'], ['0.00E+00', 'S2'], ['m/d/yyyy', 'D4'], ['mm-dd-yy', 'D4'], ['d-mmm-yy', 'D1'], ['d-mmm', 'D2'], ['mmm-yy', 'D3'], ['h:mm AM/PM', 'D7'], ['h:mm:ss AM/PM', 'D6'], ['h:mm', 'D9'], ['h:mm:ss', 'D8'],
])
const excelOnly: readonly string[] = ['color', 'parentheses', 'prefix']
export const cell = defineFunction({
  name: 'CELL', takes: ['text', 'range??'], errors: 'swallowed', asks: ['names', 'places', 'widths', 'looks'],
  needsExcel: ([about, ...rest]) => { const what = typeof about === 'string' ? about.toLowerCase() : ''; return what !== 'filename' && (rest.length === 0 || excelOnly.includes(what)) },
  calculate: (desk, about, of) => {
    if (about.toLowerCase() === 'filename') return `[${desk.title}.xlsx]${desk.sheetName(of?.sheet ?? desk.sheet)}`
    if (of === undefined) return desk.onlyExcelKnows()
    const facts = desk.about(of, 0, 0), sheet = of.sheet === desk.sheet ? '' : `${quotedSheet(desk.sheetName(of.sheet))}!`
    switch (about.toLowerCase()) {
      case 'address': return `${sheet}$${columnLetters(of.fromColumn)}$${of.fromRow}`
      case 'row': return of.fromRow
      case 'col': return of.fromColumn
      case 'contents': return desk.read(of, 0, 0) ?? 0
      case 'type': { const value = desk.read(of, 0, 0); return value === null ? 'b' : typeof value === 'string' ? 'l' : 'v' }
      case 'protect': return facts.locked ? 1 : 0
      case 'width': return Math.round(facts.columnWidth)
      case 'format': return codes.get(facts.format) ?? desk.onlyExcelKnows()
      case 'color': case 'parentheses': case 'prefix': return desk.onlyExcelKnows()
      default: return failures.value
    }
  },
})
