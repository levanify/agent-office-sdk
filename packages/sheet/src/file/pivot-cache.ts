import { calendarOf, lower } from '@office/draw'
import { element, elementsOf, writeXml, type Element } from '@office/ooxml'
import { writeBox } from '../model/address.ts'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import { groupedDate } from '../model/pivot-group.ts'
import { mostCacheCells } from '../model/pivot-status.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { Pivot } from '../model/pivot-parts.ts'
import { tableBox } from '../model/table-area.ts'
import type { SheetReader } from '../model/workbook.ts'
import type { ChangedPackage } from './changed-package.ts'
import { writeEscapedName } from './escaped-text.ts'

export const xmlns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const namespaces = { xmlns, 'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships' } as const
export const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
export const counted = (name: string, entries: readonly Element[]): Element =>
  element(name, { count: entries.length }, entries)
export const labelKey = (v: Scalar): string => JSON.stringify(typeof v === 'string' ? lower(v) : v)
class Dictionary {
  readonly #ids = new Map<string, number>()
  readonly #values: Scalar[] = []
  get values(): readonly Scalar[] {
    return this.#values
  }
  get ids(): ReadonlyMap<string, number> {
    return this.#ids
  }
  add(value: Scalar): number {
    const label = labelKey(value),
      known = this.#ids.get(label)
    if (known !== undefined) return known
    const index = this.#values.length
    this.#ids.set(label, index)
    this.#values.push(value)
    return index
  }
}
export interface Cache {
  readonly path: string
  readonly id: number
  readonly columns: ReadonlyMap<ColumnKey, Dictionary>
  readonly groups: ReadonlyMap<ColumnKey, DateGroup>
}

type Bucket = Exclude<NonNullable<Pivot['rowDates']>, 'none'>
interface DateGroup {
  readonly field: number
  readonly name: string
  readonly base: number
  readonly labels: Dictionary
  readonly members: readonly number[]
}
interface CacheRequest {
  readonly source: SheetReader
  readonly table: Table
  readonly id: number
  readonly byRange: boolean
  readonly buckets: ReadonlyMap<ColumnKey, Bucket>
  readonly date1904: boolean
  readonly isDate: (cell: Cell | undefined) => boolean
}
export const bucketsOf = (pivot: Pivot): ReadonlyMap<ColumnKey, Bucket> =>
  new Map(
    (
      [
        [pivot.rows, pivot.rowDates],
        [pivot.columns, pivot.columnDates],
      ] as const
    ).flatMap(([column, bucket]) =>
      column === undefined || bucket === undefined || bucket === 'none' ? [] : [[column, bucket] as const],
    ),
  )
function freeName(name: string, taken: ReadonlySet<string>): string {
  for (let n = 2, next = name; ; n++) {
    if (!taken.has(lower(next))) return next
    next = `${name} ${n}`
  }
}
function dateGroups(
  table: Table,
  columns: ReadonlyMap<ColumnKey, Dictionary>,
  buckets: ReadonlyMap<ColumnKey, Bucket>,
  date1904: boolean,
): ReadonlyMap<ColumnKey, DateGroup> | undefined {
  const groups = new Map<ColumnKey, DateGroup>(),
    taken = new Set(table.columns.map((field) => lower(field.name)))
  for (const [base, { column, name }] of table.columns.entries()) {
    const bucket = buckets.get(column)
    if (bucket === undefined) continue
    const labels = new Dictionary(),
      members: number[] = []
    for (const value of columns.get(column)?.values ?? []) {
      const label = typeof value === 'object' && value !== null ? undefined : groupedDate(value, bucket, date1904)
      if (label === undefined) return undefined
      members.push(labels.add(label))
    }
    const own = freeName(`${Array.from(name).slice(0, 100).join('')} (${bucket})`, taken)
    taken.add(lower(own))
    groups.set(column, { field: table.columns.length + groups.size, name: own, base, labels, members })
  }
  return groups
}
const writeGroup = ({ name, base, labels, members }: DateGroup): Element =>
  element('cacheField', { name: writeEscapedName(name), databaseField: 0 }, [
    element('fieldGroup', { base }, [
      counted(
        'discretePr',
        members.map((v) => element('x', { v })),
      ),
      counted(
        'groupItems',
        labels.values.map((value) => item(typeof value === 'number' ? String(value) : value)),
      ),
    ]),
  ])
function item(value: Scalar): Element {
  if (value === null) return element('m')
  if (typeof value === 'string') return element('s', { v: writeEscapedName(value) })
  if (typeof value === 'number') return element('n', { v: value })
  if (typeof value === 'boolean') return element('b', { v: value ? 1 : 0 })
  return element('e', { v: value.error })
}
function shared(values: readonly Scalar[]): Element {
  const numbers = values.some((v) => typeof v === 'number'),
    strings = values.some((v) => typeof v === 'string'),
    blank = values.includes(null)
  const kinds = new Set(values.filter((v) => v !== null).map((v) => typeof v))
  return element(
    'sharedItems',
    {
      count: values.length,
      containsNumber: numbers,
      containsString: strings,
      containsBlank: blank,
      containsMixedTypes: kinds.size > 1,
      containsSemiMixedTypes: kinds.size > 1 || !numbers || blank,
      containsInteger: numbers && values.every((v) => typeof v !== 'number' || Number.isInteger(v)),
    },
    values.map(item),
  )
}
function isoOf(value: number, date1904: boolean): string | undefined {
  const seconds = Math.round(value * 86_400),
    { year, month, day } = calendarOf(Math.floor(seconds / 86_400), date1904),
    two = (n: number): string => String(n).padStart(2, '0'),
    rest = seconds % 86_400
  return (!date1904 && value < 61) || year > 9999
    ? undefined
    : `${year}-${two(month)}-${two(day)}T${two(Math.floor(rest / 3600))}:${two(Math.floor(rest / 60) % 60)}:${two(rest % 60)}`
}
function sharedDates(values: readonly Scalar[], dates: ReadonlyMap<number, string | undefined>): Element {
  const found = values.map((value) => (typeof value === 'number' ? dates.get(value) : undefined)),
    days = found.filter((day) => day !== undefined).sort(),
    plain = shared(values)
  if (days.length === 0) return plain
  const numbers = values.some((value, i) => typeof value === 'number' && found[i] === undefined),
    blank = values.includes(null)
  return element(
    'sharedItems',
    {
      containsSemiMixedTypes: blank,
      containsNonDate: numbers,
      containsDate: true,
      containsString: false,
      containsBlank: blank,
      containsMixedTypes: numbers,
      containsNumber: numbers,
      minDate: days[0],
      maxDate: days.at(-1),
      count: values.length,
    },
    elementsOf(plain).map((entry, i) => (found[i] === undefined ? entry : element('d', { v: found[i] }))),
  )
}
export function cacheFor(
  out: ChangedPackage,
  { source, table, id, byRange, buckets, date1904, isDate }: CacheRequest,
): Cache | undefined {
  const box = tableBox(source, table)
  if (
    box === undefined ||
    box.lastData < box.firstData ||
    (box.lastData - box.firstData + 1) * table.columns.length > mostCacheCells
  )
    return undefined
  const columns = new Map<ColumnKey, Dictionary>()
  for (const field of table.columns) columns.set(field.column, new Dictionary())
  const records: Element[] = [],
    dates = new Map<number, string | undefined>()
  for (let r = box.firstData; r <= box.lastData; r++) {
    const row = source.rows.keyAt(r)
    if (row === undefined) return undefined
    const cells: Element[] = []
    for (const [column, dictionary] of columns) {
      const cell = source.cell(row, column),
        value = shownValue(cell)
      cells.push(element('x', { v: dictionary.add(value) }))
      if (typeof value === 'number' && buckets.has(column) && isDate(cell)) dates.set(value, isoOf(value, date1904))
    }
    records.push(element('r', {}, cells))
  }
  const groups = dateGroups(table, columns, buckets, date1904)
  if (groups === undefined) return undefined
  const path = out.freePath('xl/pivotCache/pivotCacheDefinition#.xml'),
    data = out.freePath('xl/pivotCache/pivotCacheRecords#.xml')
  out.write(
    data,
    writeXml(element('pivotCacheRecords', { xmlns, count: records.length }, records)),
    mime + 'pivotCacheRecords+xml',
  )
  const fields = table.columns.map((field) => {
    const group = groups.get(field.column)
    return element('cacheField', { name: writeEscapedName(field.name) }, [
      group === undefined
        ? shared(columns.get(field.column)?.values ?? [])
        : sharedDates(columns.get(field.column)?.values ?? [], dates),
      group === undefined ? undefined : element('fieldGroup', { par: group.field }),
    ])
  })
  const cache = element(
    'pivotCacheDefinition',
    {
      ...namespaces,
      'r:id': out.relate(path, 'pivotCacheRecords', data),
      recordCount: records.length,
      createdVersion: 6,
      refreshedVersion: 6,
      minRefreshableVersion: 3,
    },
    [
      element('cacheSource', { type: 'worksheet' }, [
        element('worksheetSource', {
          ...(byRange ? { ref: writeBox(box.box) } : { name: writeEscapedName(table.name) }),
          sheet: writeEscapedName(source.name),
        }),
      ]),
      counted('cacheFields', [...fields, ...[...groups.values()].map(writeGroup)]),
    ],
  )
  out.write(path, writeXml(cache), mime + 'pivotCacheDefinition+xml')
  return { path, id, columns, groups }
}
