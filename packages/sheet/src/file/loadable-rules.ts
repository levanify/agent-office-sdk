import { asExcelLoads } from '../calculator/excel-loads.ts'
import { loadFormula, storeFormula } from '../calculator/formula-text.ts'
import type { StoredFormula } from '../model/cell.ts'
import type { SheetParts } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { bookWithSheets, sheetWithParts } from './book-view.ts'

interface Loadable {
  readonly book: WorkbookReader
  readonly names: readonly string[]
  readonly rules: readonly string[]
}
export function loadableRules(book: WorkbookReader): Loadable {
  const changedNames = new Set<string>(),
    changedRules = new Set<string>()
  const repairing =
    (changed: (where: string) => void) =>
    (formula: StoredFormula, where: string): StoredFormula => {
      const before = loadFormula(formula),
        after = asExcelLoads(before)
      if (after === before) return formula
      changed(where)
      return storeFormula(after)
    }
  const name = repairing((where) => {
      changedNames.add(where)
    }),
    rule = repairing((where) => {
      changedRules.add(where)
    })
  const names = book.names.map((n) => ({ ...n, means: name(n.means, `the name ${n.name}`) })),
    sheets = book.sheets.map((sheet) => {
      const size = changedRules.size,
        parts = repairedParts(sheet.parts, sheet.name, rule)
      return changedRules.size === size ? sheet : sheetWithParts(sheet, parts)
    })
  const changed = { names: [...changedNames], rules: [...changedRules] }
  return changedNames.size + changedRules.size === 0
    ? { book, ...changed }
    : { book: { ...bookWithSheets(book, sheets), names }, ...changed }
}
function repairedParts(
  parts: SheetParts,
  sheet: string,
  repaired: (formula: StoredFormula, where: string) => StoredFormula,
): SheetParts {
  const input = `an input rule on ${sheet}`,
    format = `a format rule on ${sheet}`
  return {
    ...parts,
    inputRules: parts.inputRules.map((rule) => ({
      ...rule,
      ...(rule.first === undefined ? {} : { first: repaired(rule.first, input) }),
      ...(rule.second === undefined ? {} : { second: repaired(rule.second, input) }),
    })),
    formatRules: parts.formatRules.map((rule) => ({
      ...rule,
      formulas: rule.formulas.map((f) => repaired(f, format)),
      stops: rule.stops.map((s) => (s.value === undefined ? s : { ...s, value: repaired(s.value, format) })),
    })),
    tables: parts.tables.map((table) => ({
      ...table,
      columns: table.columns.map((c) => ({
        ...c,
        ...(c.formula === undefined ? {} : { formula: repaired(c.formula, `the table ${table.name}`) }),
        ...(c.totalFormula === undefined ? {} : { totalFormula: repaired(c.totalFormula, `the table ${table.name}`) }),
      })),
    })),
  }
}
