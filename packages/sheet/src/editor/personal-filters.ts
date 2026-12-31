import { filterView, isRefusal, type FileHost } from '@office/core'
import { rememberInTab, tabPreference } from '@office/draw/editor'
import { Schema } from 'effect'
import { privateRows } from '../calculator/filtering.ts'
import { boxIn } from '../model/boxes.ts'
import { Area } from '../model/cell.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

const saved = Schema.Struct({ area: Area, view: filterView })
const list = Schema.Array(saved).check(Schema.isMaxLength(50))
export type PersonalFilter = typeof saved.Type
interface Chosen {
  readonly scope: string
  readonly filter: PersonalFilter
}
interface Cached {
  readonly sheet: SheetReader
  readonly version: number
  readonly shown: SheetReader
}
export class PersonalFilters {
  readonly #host: FileHost<WorkbookReader>
  #active: Chosen | undefined
  #cached: Cached | undefined
  constructor(host: FileHost<WorkbookReader>) {
    this.#host = host
  }
  #scope(sheet: SheetReader): string {
    const { id, me } = this.#host.view()
    return JSON.stringify(['office.sheet.filters', me?.id, id, sheet.id])
  }
  readonly choices = (sheet: SheetReader): readonly PersonalFilter[] => {
    if (this.#host.view().me === undefined) return []
    const read = tabPreference(this.#scope(sheet), list)
    return isRefusal(read) ? [] : (read ?? [])
  }
  readonly store = (sheet: SheetReader, name: string, filter?: PersonalFilter): boolean => {
    if (this.#host.view().me === undefined) return false
    const others = this.choices(sheet).filter((f) => f.view.name !== name)
    if (filter !== undefined) others.push(filter)
    return others.length <= 50 && rememberInTab(this.#scope(sheet), others.length === 0 ? undefined : others) === true
  }
  readonly apply = (sheet: SheetReader, filter: PersonalFilter | undefined): void => {
    this.#active = filter === undefined ? undefined : { scope: this.#scope(sheet), filter }
    this.#cached = undefined
  }
  readonly active = (sheet: SheetReader): PersonalFilter | undefined =>
    this.#active?.scope === this.#scope(sheet) ? this.#active.filter : undefined
  readonly showing = (sheet: SheetReader, version: number): SheetReader => {
    if (this.#active === undefined) return sheet
    const filter = this.active(sheet)
    if (filter === undefined) return sheet
    if (this.#cached?.sheet === sheet && this.#cached.version === version) return this.#cached.shown
    const box = boxIn(sheet, filter.area)
    if (box === undefined) return sheet
    const rows = privateRows(this.#host.view().reader, sheet, box, filter.view)
    if (isRefusal(rows)) return sheet
    const visible = new Set(rows),
      rowSizes = new Map(sheet.rowSizes)
    for (let r = box.fromRow + 1; r <= box.toRow; r++) {
      const id = sheet.rows.keyAt(r)
      if (id !== undefined && !visible.has(r))
        rowSizes.set(
          id,
          Schema.decodeUnknownSync(LineSize)({
            level: 0,
            folded: false,
            ...rowSizes.get(id),
            hidden: true,
            filtered: true,
          }),
        )
    }
    const { name, visibility, parts, filledRows, used } = sheet
    const shown = { ...sheet, name, visibility, parts, filledRows, used, rowSizes }
    this.#cached = { sheet, version, shown }
    return shown
  }
}
