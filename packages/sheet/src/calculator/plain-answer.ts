import { boxOfReference } from './formula-reference.ts'
import { shownValue, type Formula, type Scalar } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export function plainAnswer(
  { parts }: Formula,
  book: WorkbookReader,
  sheet: SheetReader,
): { readonly value: Scalar } | undefined {
  const kept = parts.filter((p) => typeof p !== 'string' || (p.trim() !== '' && p.trim() !== '=')),
    [only] = kept
  if (kept.length !== 1 || only === undefined) return undefined
  if (typeof only !== 'string') {
    if (only.lastSheet !== undefined) return undefined
    const on = only.sheet === undefined ? sheet : book.sheet(only.sheet),
      box = on === undefined ? undefined : boxOfReference(on, only)
    return on === undefined || box === undefined || box.fromRow !== box.toRow || box.fromColumn !== box.toColumn
      ? undefined
      : { value: shownValue(on.cell(only.area.fromRow, only.area.fromColumn)) }
  }
  const text = only.trim().replace(/^=/, '').trim()
  if (/^[+-]?(\d+(\.\d*)?|\.\d+)(e[+-]?\d+)?$/i.test(text)) return { value: Number(text) }
  const percent = /^([+-]?\d+(\.\d+)?)%$/.exec(text)
  if (percent !== null) return { value: Number(percent[1]) / 100 }
  if (/^"([^"]|"")*"$/.test(text)) return { value: text.slice(1, -1).replaceAll('""', '"') }
  return /^true$/i.test(text) ? { value: true } : /^false$/i.test(text) ? { value: false } : undefined
}
