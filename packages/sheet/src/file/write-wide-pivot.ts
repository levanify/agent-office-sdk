import { isRefusal } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import { pivotReport } from '../model/pivot-report.ts'
import { compare, type Label, type PivotReport } from '../model/pivot-group.ts'
import { nameOfValue, rowFieldsOf, valuesOf } from '../model/pivot-fields.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { Pivot } from '../model/pivot-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import { writeEscapedName } from './escaped-text.ts'
import { counted, labelKey, xmlns, type Cache } from './pivot-cache.ts'
import { firstMeasure, itemsInFile, measureShown, nativeAggregate, sorts } from './pivot-measures-in-file.ts'

interface WidePivot {
  readonly sheet: SheetReader
  readonly pivot: Pivot
  readonly source: SheetReader
  readonly table: Table
  readonly cache: Cache
  readonly name: string
  readonly date1904: boolean
}
const valuesField = -2
const same = (a: Scalar, b: Scalar): boolean => JSON.stringify(a) === JSON.stringify(b)
function isShown(sheet: SheetReader, pivot: Pivot, { cells }: PivotReport): boolean {
  const box = boxIn(sheet, pivot.area)
  return (
    box !== undefined &&
    cells.length === box.toRow - box.fromRow + 1 &&
    cells.every((line, r) => {
      const row = sheet.rows.keyAt(box.fromRow + r)
      return line.every((value, c) => {
        const column = sheet.columns.keyAt(box.fromColumn + c)
        return row !== undefined && column !== undefined && same(shownValue(sheet.cell(row, column)), value)
      })
    })
  )
}
interface Members {
  readonly items: readonly number[]
  readonly at: ReadonlyMap<string, number>
}
function membersOf(cache: Cache, column: ColumnKey, labels: readonly Label[]): Members | undefined {
  const dictionary = cache.groups.get(column)?.labels ?? cache.columns.get(column),
    known = new Map(labels.map((label) => [labelKey(label), label])),
    sorted = [...known.values()].sort(compare),
    items = sorted.map((label) => dictionary?.ids.get(labelKey(label)))
  const found = items.filter((x) => x !== undefined)
  return found.length === items.length
    ? { items: found, at: new Map(sorted.map((label, i) => [labelKey(label), i])) }
    : undefined
}
const x = (v: number | undefined): Element => element('x', v === undefined || v === 0 ? {} : { v })

function rowItems(report: PivotReport, fields: readonly Members[], compact: boolean): Element {
  let before: readonly Label[] = []
  return counted(
    'rowItems',
    (report.lines ?? []).map(({ kind, path }) => {
      if (kind === 'grand') return element('i', { t: 'grand' }, [x(0)])
      const index = path.map((label, level) => fields[level]?.at.get(labelKey(label))),
        shared = path.findIndex(
          (label, level) => level >= before.length || labelKey(label) !== labelKey(before[level] ?? null),
        ),
        repeated = kind === 'subtotal' || compact ? path.length - 1 : Math.max(0, shared)
      before = kind === 'subtotal' ? [] : path
      return element(
        'i',
        { t: kind === 'subtotal' ? 'default' : undefined, r: repeated === 0 ? undefined : repeated },
        index.slice(repeated).map(x),
      )
    }),
  )
}
function columnItems({ across = [] }: PivotReport, field: Members | undefined, values: number): Element {
  return counted(
    'colItems',
    across.map(({ label, value }) => {
      const i = value === 0 ? undefined : value
      if (label === undefined)
        return field === undefined
          ? element('i', { i }, values === 1 ? [] : [x(value)])
          : element('i', { t: 'grand', i }, [x(0)])
      const own = x(field?.at.get(labelKey(label)))
      return value === 0 ? element('i', {}, values === 1 ? [own] : [own, x(0)]) : element('i', { r: 1, i }, [x(value)])
    }),
  )
}

export function wideDefinition({ sheet, pivot, source, table, cache, name, date1904 }: WidePivot): Element | undefined {
  const report = pivotReport({ sheet: source, table }, pivot, date1904),
    box = boxIn(sheet, pivot.area)
  if (isRefusal(report) || box === undefined || !isShown(sheet, pivot, report)) return undefined
  const rows = rowFieldsOf(pivot),
    values = valuesOf(pivot),
    compact = pivot.layout === 'compact',
    lines = report.lines ?? [],
    rowMembers = rows.map((column, level) =>
      membersOf(
        cache,
        column,
        lines.flatMap(({ path }) => (path.length > level ? [path[level] ?? null] : [])),
      ),
    ),
    columnMembers =
      pivot.columns === undefined
        ? undefined
        : membersOf(
            cache,
            pivot.columns,
            (report.across ?? []).flatMap(({ label }) => (label === undefined ? [] : [label])),
          ),
    known = rowMembers.filter((m) => m !== undefined)
  if (known.length !== rows.length || (pivot.columns !== undefined && columnMembers === undefined)) return undefined
  const indexOf = (id: ColumnKey): number => table.columns.findIndex((c) => c.column === id),
    axisField = (column: ColumnKey): number => cache.groups.get(column)?.field ?? indexOf(column),
    title = (id: ColumnKey): string | undefined => table.columns[indexOf(id)]?.name,
    plain = compact ? {} : { compact: 0, outline: 0 }
  const pivotField = (column: ColumnKey | undefined, dataField: boolean): Element => {
    const level = column === undefined ? -1 : rows.indexOf(column),
      members =
        level === -1 ? (column !== undefined && column === pivot.columns ? columnMembers : undefined) : known[level],
      order = level === -1 ? undefined : sorts.get(pivot.rowOrder)
    return element(
      'pivotField',
      {
        axis: members === undefined ? undefined : level === -1 ? 'axisCol' : 'axisRow',
        dataField: dataField ? 1 : undefined,
        ...plain,
        showAll: 0,
        sortType: order,
      },
      members === undefined || column === undefined
        ? []
        : [
            itemsInFile(cache.groups.get(column)?.labels ?? cache.columns.get(column), members.items, column, pivot),
            order === undefined ? undefined : firstMeasure(),
          ],
    )
  }
  const several = values.length > 1,
    acrossFields = [
      ...(pivot.columns === undefined ? [] : [axisField(pivot.columns)]),
      ...(several ? [valuesField] : []),
    ]
  return element(
    'pivotTableDefinition',
    {
      xmlns,
      name,
      cacheId: cache.id,
      dataCaption: 'Values',
      rowHeaderCaption: compact && rows.length === 1 ? title(pivot.rows) : undefined,
      colHeaderCaption: compact && pivot.columns !== undefined ? title(pivot.columns) : undefined,
      updatedVersion: 6,
      createdVersion: 6,
      minRefreshableVersion: 3,
      ...(compact ? { outline: 1, outlineData: 1 } : { compact: 0, compactData: 0, outline: 0, outlineData: 0 }),
      multipleFieldFilters: 0,
    },
    [
      element('location', {
        ref: writeBox(box),
        firstHeaderRow: pivot.columns === undefined && several ? 0 : 1,
        firstDataRow: report.headings,
        firstDataCol: report.labels,
      }),
      counted('pivotFields', [
        ...table.columns.map(({ column }) =>
          pivotField(
            cache.groups.has(column) ? undefined : column,
            values.some((v) => v.column === column),
          ),
        ),
        ...[...cache.groups.keys()].map((column) => pivotField(column, false)),
      ]),
      counted(
        'rowFields',
        rows.map((column) => element('field', { x: axisField(column) })),
      ),
      rowItems(report, known, compact),
      acrossFields.length === 0
        ? undefined
        : counted(
            'colFields',
            acrossFields.map((field) => element('field', { x: field })),
          ),
      columnItems(report, columnMembers, values.length),
      counted(
        'dataFields',
        values.map((value) =>
          element('dataField', {
            name: writeEscapedName(nameOfValue(value, title)),
            fld: indexOf(value.column),
            subtotal: nativeAggregate(value.aggregate),
            ...measureShown(pivot.showAs),
          }),
        ),
      ),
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
