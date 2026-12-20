import { mostCacheCells } from '../model/pivot-status.ts'
import { lower } from '@office/draw'
import { attribute, childrenOf, element, withChildren, writeXml, type Element } from '@office/ooxml'
import { pivotSource } from '../model/pivot-source.ts'
import { writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { ColumnKey, SheetId } from '../model/ids.ts'
import type { Pivot, Table } from '../model/sheet-parts.ts'
import { tableBox } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { ChangedPackage } from './changed-package.ts'
import { writeEscapedName } from './escaped-text.ts'

const xmlns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const namespaces = { xmlns, 'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships' } as const
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
const counted = (name: string, entries: readonly Element[]): Element => element(name, { count: entries.length }, entries)
const key = (v: Scalar): string => JSON.stringify(typeof v === 'string' ? lower(v) : v)
class Dictionary {
  readonly #ids = new Map<string, number>()
  readonly #values: Scalar[] = []
  get values(): readonly Scalar[] { return this.#values }
  get ids(): ReadonlyMap<string, number> { return this.#ids }
  add(value: Scalar): number {
    const label = key(value), known = this.#ids.get(label)
    if (known !== undefined) return known
    const index = this.#values.length
    this.#ids.set(label, index)
    this.#values.push(value)
    return index
  }
}
interface Cache { readonly path: string; readonly id: number; readonly columns: ReadonlyMap<ColumnKey, Dictionary> }

function item(value: Scalar): Element {
  if (value === null) return element('m')
  if (typeof value === 'string') return element('s', { v: writeEscapedName(value) })
  if (typeof value === 'number') return element('n', { v: value })
  if (typeof value === 'boolean') return element('b', { v: value ? 1 : 0 })
  return element('e', { v: value.error })
}
function shared(values: readonly Scalar[]): Element {
  const numbers = values.some((v) => typeof v === 'number'), strings = values.some((v) => typeof v === 'string'), blank = values.includes(null)
  const kinds = new Set(values.filter((v) => v !== null).map((v) => typeof v))
  return element('sharedItems', {
    count: values.length, containsNumber: numbers, containsString: strings, containsBlank: blank, containsMixedTypes: kinds.size > 1,
    containsSemiMixedTypes: kinds.size > 1 || !numbers || blank, containsInteger: numbers && values.every((v) => typeof v !== 'number' || Number.isInteger(v)),
  }, values.map(item))
}
function cacheFor(out: ChangedPackage, source: SheetReader, table: Table, id: number, byRange: boolean): Cache | undefined {
  const box = tableBox(source, table)
  if (box === undefined || box.lastData < box.firstData || (box.lastData - box.firstData + 1) * table.columns.length > mostCacheCells) return undefined
  const columns = new Map<ColumnKey, Dictionary>()
  for (const field of table.columns) columns.set(field.column, new Dictionary())
  const records: Element[] = []
  for (let r = box.firstData; r <= box.lastData; r++) {
    const row = source.rows.keyAt(r)
    if (row === undefined) return undefined
    const cells: Element[] = []
    for (const [column, dictionary] of columns) {
      cells.push(element('x', { v: dictionary.add(shownValue(source.cell(row, column))) }))
    }
    records.push(element('r', {}, cells))
  }
  const path = out.freePath('xl/pivotCache/pivotCacheDefinition#.xml'), data = out.freePath('xl/pivotCache/pivotCacheRecords#.xml')
  out.write(data, writeXml(element('pivotCacheRecords', { xmlns, count: records.length }, records)), mime + 'pivotCacheRecords+xml')
  const fields = table.columns.map((field) => element('cacheField', { name: writeEscapedName(field.name) }, [shared(columns.get(field.column)?.values ?? [])]))
  const cache = element('pivotCacheDefinition', { ...namespaces, 'r:id': out.relate(path, 'pivotCacheRecords', data), recordCount: records.length, createdVersion: 6, refreshedVersion: 6, minRefreshableVersion: 3 }, [
    element('cacheSource', { type: 'worksheet' }, [element('worksheetSource', { ...(byRange ? { ref: writeBox(box.box) } : { name: writeEscapedName(table.name) }), sheet: writeEscapedName(source.name) })]),
    counted('cacheFields', fields),
  ])
  out.write(path, writeXml(cache), mime + 'pivotCacheDefinition+xml')
  return { path, id, columns }
}
function positions(cache: Cache, column: ColumnKey, labels: readonly Scalar[]): readonly number[] | undefined {
  const dictionary = cache.columns.get(column)
  if (dictionary === undefined || labels.length !== dictionary.values.length) return undefined
  const found: number[] = []
  for (const label of labels) {
    const index = dictionary.ids.get(key(label)) ?? (label === '(blank)' ? dictionary.ids.get(key(null)) : undefined)
    if (index === undefined) return undefined
    found.push(index)
  }
  return new Set(found).size === labels.length ? found : undefined
}
function axis(prefix: 'row' | 'col', field: number, items: readonly number[]): readonly Element[] {
  return [
    counted(prefix + 'Fields', [element('field', { x: field })]),
    counted(prefix + 'Items', [...items.map((_, index) => element('i', {}, [element('x', { v: index })])), element('i', { t: 'grand' }, [element('x')])]),
  ]
}
function report(sheet: SheetReader, pivot: Pivot, table: Table, cache: Cache, name: string): Element | undefined {
  const box = boxIn(sheet, pivot.area)
  if (box === undefined) return undefined
  const value = (r: number, c: number): Scalar => {
    const row = sheet.rows.keyAt(r), column = sheet.columns.keyAt(c)
    return row === undefined || column === undefined ? null : shownValue(sheet.cell(row, column))
  }
  const rows = positions(cache, pivot.rows, Array.from({ length: box.toRow - box.fromRow - 2 }, (_, i) => value(box.fromRow + i + 2, box.fromColumn)))
  const columns = positions(cache, pivot.columns, Array.from({ length: box.toColumn - box.fromColumn - 1 }, (_, i) => value(box.fromRow + 1, box.fromColumn + i + 1)))
  const indexOf = (id: ColumnKey) => table.columns.findIndex((c) => c.column === id)
  const data = indexOf(pivot.values), field = table.columns[data]
  if (rows === undefined || columns === undefined || field === undefined) return undefined
  const fields = table.columns.map(({ column }) => {
    const series = column === pivot.rows ? rows : column === pivot.columns ? columns : undefined
    return element('pivotField', { axis: column === pivot.rows ? 'axisRow' : column === pivot.columns ? 'axisCol' : undefined, dataField: column === pivot.values ? 1 : undefined, showAll: 0 },
      series === undefined ? [] : [counted('items', [...series.map((x) => element('item', { x })), element('item', { t: 'default' })])])
  })
  return element('pivotTableDefinition', { xmlns, name, cacheId: cache.id, dataCaption: 'Values', rowHeaderCaption: table.columns[indexOf(pivot.rows)]?.name, colHeaderCaption: table.columns[indexOf(pivot.columns)]?.name, updatedVersion: 6, createdVersion: 6, minRefreshableVersion: 3, compact: 0, compactData: 0, outline: 0, outlineData: 0 }, [
    element('location', { ref: writeBox(box), firstHeaderRow: 1, firstDataRow: 2, firstDataCol: 1 }),
    counted('pivotFields', fields),
    ...axis('row', indexOf(pivot.rows), rows), ...axis('col', indexOf(pivot.columns), columns),
    counted('dataFields', [element('dataField', { name: writeEscapedName(`${pivot.aggregate} of ${field.name}`), fld: data, subtotal: pivot.aggregate })]),
    element('pivotTableStyleInfo', { name: 'PivotStyleLight16', showRowHeaders: 1, showColHeaders: 1, showRowStripes: 0, showColStripes: 0, showLastColumn: 1 }),
  ])
}
export function writePivots(book: WorkbookReader, parts: ReadonlyMap<SheetId, string>, out: ChangedPackage, workbook: string, prior: Element | undefined): Element | undefined {
  const old = prior === undefined ? [] : childrenOf(prior, 'pivotCache'), caches = new Map<string, Cache>(), added: Element[] = []
  let id = old.reduce((largest, e) => Math.max(largest, Number(attribute(e, 'cacheId') ?? 0)), 0)
  for (const sheet of book.sheets) for (const pivot of sheet.parts.pivots ?? []) {
    const source = book.sheet(pivot.source), table = pivotSource(book, pivot)?.table, part = parts.get(sheet.id)
    if (source === undefined || table === undefined || part === undefined) continue
    let cache = caches.get(table.id)
    if (cache === undefined) {
      cache = cacheFor(out, source, table, ++id, pivot.sourceArea !== undefined)
      if (cache === undefined) continue
      caches.set(table.id, cache)
      added.push(element('pivotCache', { cacheId: cache.id, 'r:id': out.relate(workbook, 'pivotCacheDefinition', cache.path) }))
    }
    const path = out.freePath('xl/pivotTables/pivotTable#.xml'), name = 'OfficePivot' + path.replace(/\D/g, '')
    const made = report(sheet, pivot, table, cache, name)
    if (made === undefined) continue
    out.write(path, writeXml(made), mime + 'pivotTable+xml')
    out.relate(part, 'pivotTable', path)
    out.relate(path, 'pivotCacheDefinition', cache.path)
  }
  return added.length === 0 ? undefined : withChildren(prior ?? element('pivotCaches'), [...old, ...added])
}
