import { quotedSheet, writeBox } from '../model/address.ts'
import { BoxIndex } from '../model/box-index.ts'
import { boxIn } from '../model/boxes.ts'
import type { Scalar } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { InputRule } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { calculatorOf } from './calculate.ts'
import { boxOf, InputRules, isPlain, ruleAt, type RuleSpot } from './input-rules.ts'

function inputRegions(sheet: SheetReader): (spot: RuleSpot) => InputRule | undefined {
  const index = new BoxIndex<number>()
  const rules = sheet.parts.inputRules
  for (const [priority, rule] of rules.entries())
    for (const area of rule.areas) {
      const box = boxIn(sheet, area)
      if (box !== undefined) index.add(box, priority)
    }
  return (spot) => {
    let first = rules.length
    for (const priorities of index.crossing([boxOf(spot)]).values())
      for (const priority of priorities) first = Math.min(first, priority)
    return rules[first]
  }
}

interface Proposed {
  readonly row: RowKey
  readonly column: ColumnKey
  readonly content: { readonly typed?: Scalar | undefined; readonly formula?: unknown }
}
export function blockedPaste(
  book: WorkbookReader,
  sheet: SheetReader,
  writes: readonly Proposed[],
): string | undefined {
  if (sheet.parts.inputRules.length === 0) return undefined
  const lookup = writes.length > 1 ? inputRegions(sheet) : (spot: RuleSpot) => ruleAt(sheet, spot)
  const checks: { readonly rule: InputRule; readonly spot: RuleSpot; readonly value: Scalar }[] = []
  for (const { row, column, content } of writes) {
    const r = sheet.rows.positionOf(row),
      c = sheet.columns.positionOf(column)
    if (r === undefined || c === undefined) return 'A selected cell is no longer here'
    const spot = { row: r, column: c },
      rule = lookup(spot)
    if (rule?.strict === 'stop' && rule.silent !== true && rule.kind !== 'none')
      checks.push({ rule, spot, value: content.typed ?? null })
  }
  if (checks.length === 0) return undefined
  if (writes.some((w) => w.content.formula !== undefined))
    return 'This paste includes formulas and cells with stop rules. Paste values so their rules can be checked together'
  const dynamic = checks.some(({ rule }) => [rule.first, rule.second].some((f) => f !== undefined && !isPlain(f)))
  const calc = calculatorOf(book)
  if (dynamic) calc?.readAhead()
  const judge = (): string[] => {
    const rules = new InputRules(book, sheet, dynamic ? calc?.workings.cells : undefined),
      failed: string[] = []
    for (const { rule, spot, value } of checks)
      if (rules.judge(rule, spot, value) !== 'fits') failed.push(quotedSheet(sheet.name) + '!' + writeBox(boxOf(spot)))
    return failed
  }
  const failed = dynamic
    ? calc?.suppose(
        writes.map(({ row, column, content }) => ({ sheet: sheet.id, row, column, value: content.typed ?? null })),
        judge,
      )
    : judge()
  if (failed === undefined) return 'The input rules could not be checked. No cells were changed'
  return failed.length === 0 ? undefined : 'Check the input rules for ' + failed.join(', ') + '. No cells were changed'
}
