import { firstMeasure, itemsInFile, measureShown, nativeAggregate, sorts } from './pivot-measures-in-file.ts'
import { NumberFormats } from '@office/draw'
import { attribute, childrenOf, element, withChildren, writeXml, type Element } from '@office/ooxml'
import { pivotSource } from '../model/pivot-source.ts'
import { writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { isWide } from '../model/pivot-fields.ts'
import { wideDefinition } from './write-wide-pivot.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { ColumnKey, SheetId } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { Pivot } from '../model/pivot-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { ChangedPackage } from './changed-package.ts'
import { writeEscapedName } from './escaped-text.ts'
import { bucketsOf, cacheFor, counted, labelKey, mime, xmlns, type Cache } from './pivot-cache.ts'

const dictionaryOf = (cache: Cache, column: ColumnKey) => cache.groups.get(column)?.labels ?? cache.columns.get(column)
function positions(
  cache: Cache,
  column: ColumnKey,
  labels: readonly Scalar[],
  isFiltered: boolean,
): readonly number[] | undefined {
  const dictionary = dictionaryOf(cache, column)
  if (dictionary === undefined || (!isFiltered && labels.length !== dictionary.values.length)) return undefined
  const found: number[] = []
  for (const label of labels) {
    const index =
      dictionary.ids.get(labelKey(label)) ?? (label === '(blank)' ? dictionary.ids.get(labelKey(null)) : undefined)
    if (index === undefined) return undefined
    found.push(index)
  }
  return new Set(found).size === labels.length ? found : undefined
}
function axis(prefix: 'row' | 'col', field: number, items: readonly number[]): readonly Element[] {
  return [
    counted(prefix + 'Fields', [element('field', { x: field })]),
    counted(prefix + 'Items', [
      ...items.map((_, index) => element('i', {}, [element('x', { v: index })])),
      element('i', { t: 'grand' }, [element('x')]),
    ]),
  ]
}
function report(sheet: SheetReader, pivot: Pivot, table: Table, cache: Cache, name: string): Element | undefined {
  const box = boxIn(sheet, pivot.area)
  if (box === undefined) return undefined
  const value = (r: number, c: number): Scalar => {
    const row = sheet.rows.keyAt(r),
      column = sheet.columns.keyAt(c)
    return row === undefined || column === undefined ? null : shownValue(sheet.cell(row, column))
  }
  if (pivot.columns === undefined || isWide(pivot)) return undefined
  const rows = positions(
    cache,
    pivot.rows,
    Array.from({ length: box.toRow - box.fromRow - 2 }, (_, i) => value(box.fromRow + i + 2, box.fromColumn)),
    pivot.filter !== undefined,
  )
  const columns = positions(
    cache,
    pivot.columns,
    Array.from({ length: box.toColumn - box.fromColumn - 1 }, (_, i) => value(box.fromRow + 1, box.fromColumn + i + 1)),
    pivot.filter !== undefined,
  )
  const indexOf = (id: ColumnKey) => table.columns.findIndex((c) => c.column === id)
  const data = indexOf(pivot.values),
    field = table.columns[data]
  if (rows === undefined || columns === undefined || field === undefined) return undefined
  const pivotField = (column: ColumnKey | undefined, dataField: boolean): Element => {
    const series =
        column === undefined
          ? undefined
          : column === pivot.rows
            ? rows
            : column === pivot.columns
              ? columns
              : undefined,
      order = column === pivot.rows ? sorts.get(pivot.rowOrder) : undefined
    return element(
      'pivotField',
      {
        axis: series === undefined ? undefined : column === pivot.rows ? 'axisRow' : 'axisCol',
        dataField: dataField ? 1 : undefined,
        showAll: 0,
        sortType: order,
      },
      series === undefined || column === undefined
        ? []
        : [
            itemsInFile(dictionaryOf(cache, column), series, column, pivot),
            order === undefined ? undefined : firstMeasure(),
          ],
    )
  }
  const fields = [
    ...table.columns.map(({ column }) =>
      pivotField(cache.groups.has(column) ? undefined : column, column === pivot.values),
    ),
    ...[...cache.groups.keys()].map((column) => pivotField(column, false)),
  ]
  const title = value(box.fromRow, box.fromColumn)
  const axisField = (column: ColumnKey): number => cache.groups.get(column)?.field ?? indexOf(column)
  return element(
    'pivotTableDefinition',
    {
      xmlns,
      name,
      cacheId: cache.id,
      dataCaption: 'Values',
      rowHeaderCaption: table.columns[indexOf(pivot.rows)]?.name,
      colHeaderCaption: table.columns[indexOf(pivot.columns)]?.name,
      updatedVersion: 6,
      createdVersion: 6,
      minRefreshableVersion: 3,
      compact: 0,
      compactData: 0,
      outline: 0,
      outlineData: 0,
    },
    [
      element('location', { ref: writeBox(box), firstHeaderRow: 1, firstDataRow: 2, firstDataCol: 1 }),
      counted('pivotFields', fields),
      ...axis('row', axisField(pivot.rows), rows),
      ...axis('col', axisField(pivot.columns), columns),
      counted('dataFields', [
        element('dataField', {
          name: writeEscapedName(
            pivot.showAs !== undefined && typeof title === 'string'
              ? title
              : (pivot.valueName ?? `${pivot.aggregate} of ${field.name}`),
          ),
          fld: data,
          subtotal: nativeAggregate(pivot.aggregate),
          ...measureShown(pivot.showAs),
        }),
      ]),
      element('pivotTableStyleInfo', {
        name: 'PivotStyleLight16',
        showRowHeaders: 1,
        showColHeaders: 1,
        showRowStripes: 0,
        showColStripes: 0,
        showLastColumn: 1,
      }),
    ],
  )
}
export function writePivots(
  book: WorkbookReader,
  parts: ReadonlyMap<SheetId, string>,
  out: ChangedPackage,
  workbook: string,
  prior: Element | undefined,
): Element | undefined {
  const formats = new NumberFormats({ date1904: book.calculation.date1904 })
  const old = prior === undefined ? [] : childrenOf(prior, 'pivotCache'),
    caches = new Map<string, Cache>(),
    added: Element[] = []
  let id = old.reduce((largest, e) => Math.max(largest, Number(attribute(e, 'cacheId') ?? 0)), 0)
  for (const sheet of book.sheets)
    for (const pivot of sheet.parts.pivots ?? []) {
      const source = book.sheet(pivot.source),
        table = pivotSource(book, pivot)?.table,
        part = parts.get(sheet.id)
      if (source === undefined || table === undefined || part === undefined) continue
      const buckets = bucketsOf(pivot),
        sharing = JSON.stringify([
          table.id,
          ...table.columns.flatMap(({ column }) => {
            const bucket = buckets.get(column)
            return bucket === undefined ? [] : [column, bucket]
          }),
        ])
      let cache = caches.get(sharing)
      if (cache === undefined) {
        cache = cacheFor(out, {
          source,
          table,
          id: ++id,
          byRange: pivot.sourceArea !== undefined,
          buckets,
          date1904: book.calculation.date1904,
          isDate: (cell) => cell !== undefined && formats.isDate(book.style(cell.style).numberFormat),
        })
        if (cache === undefined) continue
        caches.set(sharing, cache)
        added.push(
          element('pivotCache', {
            cacheId: cache.id,
            'r:id': out.relate(workbook, 'pivotCacheDefinition', cache.path),
          }),
        )
      }
      const path = out.freePath('xl/pivotTables/pivotTable#.xml'),
        name = 'OfficePivot' + path.replace(/\D/g, '')
      const made = isWide(pivot)
        ? wideDefinition({ sheet, pivot, source, table, cache, name, date1904: book.calculation.date1904 })
        : report(sheet, pivot, table, cache, name)
      if (made === undefined) continue
      out.write(path, writeXml(made), mime + 'pivotTable+xml')
      out.relate(part, 'pivotTable', path)
      out.relate(path, 'pivotCacheDefinition', cache.path)
    }
  return added.length === 0 ? undefined : withChildren(prior ?? element('pivotCaches'), [...old, ...added])
}
