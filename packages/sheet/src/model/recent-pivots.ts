import type { ColumnKey } from './ids.ts'
import type { PivotReport } from './pivot-report.ts'
import type { SheetMoment, SheetReader } from './workbook.ts'

interface Entry {
  readonly report: PivotReport
  readonly at: SheetMoment
  readonly fields: ReadonlySet<ColumnKey>
}

export class RecentPivots {
  readonly #saved = new Map<string, Entry>()
  read(sheet: SheetReader, key: string): PivotReport | undefined {
    const entry = this.#saved.get(key)
    if (entry === undefined) return undefined
    this.#saved.delete(key)
    const touched = sheet.columnsTouched?.(entry.at)
    if (touched?.columns === undefined || touched.columns.some((field) => entry.fields.has(field))) return undefined
    this.#saved.set(key, { ...entry, at: touched.now })
    return entry.report
  }
  keep(sheet: SheetReader, key: string, fields: readonly ColumnKey[], report: PivotReport): void {
    const at = sheet.columnsTouched?.(undefined).now
    if (at === undefined) return
    const oldest = this.#saved.keys().next()
    if (this.#saved.size >= 4 && !oldest.done) this.#saved.delete(oldest.value)
    this.#saved.set(key, { report, fields: new Set(fields), at })
  }
}
