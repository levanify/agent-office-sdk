import {
  atAnchor,
  output,
  outputFields,
  Change,
  linkedTo,
  checkOutput,
  applyOutput,
} from '../../changing/pivot-output.ts'
import { selectedWindow } from '../../changing/pivot-window.ts'
import { defineEdit, isRefusal, listOf, placeFrom, record, refuse } from '@office/core'
import { chartFromTable, chartStepTouches } from '@office/draw'
import { blockOf } from '../../calculator/chart-cells.ts'
import { chartsEdited } from '../../changing/book-charts.ts'
import { drawingAt } from '../../changing/placing-drawings.ts'
import { amount, words } from '../../changing/lasting.ts'
import { filterOwner } from '../../model/pivot-status.ts'
import { pivotReport } from '../../model/pivot-report.ts'
import { nameOfValue, rowFieldsOf, valuesOf } from '../../model/pivot-fields.ts'
import { PivotInput } from '../../changing/pivot-input.ts'
import { pivotFormula } from '../../changing/pivot-formula.ts'
import { missing } from '../../changing/refusing.ts'
import { pivotSource, rangeSource } from '../../model/pivot-source.ts'
import { tableNamed } from '../../changing/table-shape.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locate, locateCell } from '../../changing/where.ts'
import { writeReasons } from '../../changing/writing.ts'
import { areaIn, boxIn } from '../../model/boxes.ts'
import type { SheetId, ColumnKey } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfArea, placeOfTable } from '../../model/place.ts'
import { type Pivot, type PivotValue } from '../../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setPivot = defineEdit<WorkbookReader, Workbook>()({
  name: 'setPivot',
  version: 1,
  role: 'editor',
  says: 'Summarize a table or range by one or more row fields, with or without a column field, and one or more values. Link filtersFrom or use null to detach. A pivot keeps its numbers when the source changes: refresh it with only "at"',
  input: PivotInput,
  stored: record({ ...outputFields, linked: listOf(Change).optional() }),
  refuses: [...writeReasons, 'too_large', 'in_the_way', 'changed_since'],
  resolve: (
    book,
    {
      at,
      moveTo,
      source,
      rows,
      columns,
      values,
      aggregate,
      remove,
      rowDates,
      columnDates,
      rowOrder,
      showAs,
      filter,
      dateWindow,
      filtersFrom,
      expression,
      chart,
      layout,
    },
  ) => {
    const found = locateCell(book, at)
    if (isRefusal(found)) return found
    const { sheet, area } = found,
      old = atAnchor(sheet, area)
    if (moveTo !== undefined && (remove || old === undefined))
      return refuse('invalid', 'Move an existing pivot by its top left cell without removing it')
    const destination = moveTo === undefined ? found : locateCell(book, moveTo)
    if (isRefusal(destination)) return destination
    const followers = old === undefined ? [] : linkedTo(book, sheet.id, area)
    if (followers.length > 0 && remove)
      return refuse('in_the_way', 'Detach the pivots that use these filters before removing this pivot')
    if (remove)
      return old === undefined ? missing('The pivot') : { sheet: sheet.id, old, writes: output(sheet, old.area, []) }
    const region = source?.includes('!') === true ? locate(book, source) : undefined
    if (isRefusal(region)) return region
    const sourceArea = source === undefined ? old?.sourceArea : region?.area
    const range = region?.whole === 'cells' ? rangeSource(region.sheet, region.area) : undefined
    if (region !== undefined && range === undefined)
      return refuse(
        'invalid',
        'Use a bounded range of at most 500,000 cells with a text heading above every column and data rows',
      )
    const from =
      source === undefined
        ? old === undefined
          ? undefined
          : pivotSource(book, old)
        : region !== undefined && range !== undefined
          ? { sheet: region.sheet, table: range }
          : tableNamed(book, source)
    if (from === undefined)
      return source === undefined && old !== undefined
        ? missing('The source table')
        : refuse('invalid', 'Give a table name or a source like Sales!A1:C40')
    let link = filtersFrom === null ? undefined : old?.filtersFrom
    if (typeof filtersFrom === 'string') {
      const anchor = locateCell(book, filtersFrom)
      if (isRefusal(anchor)) return anchor
      link = { sheet: anchor.sheet.id, row: anchor.area.fromRow, column: anchor.area.fromColumn }
    }
    const owner = link === undefined ? undefined : filterOwner(book, link)?.pivot
    if (
      link !== undefined &&
      (owner === undefined ||
        owner === old ||
        owner.table !== from.table.id ||
        owner.source !== from.sheet.id ||
        followers.length > 0)
    )
      return refuse('invalid', 'Link directly to a different independent pivot on the same table')
    if (link !== undefined && (filter !== undefined || dateWindow !== undefined))
      return refuse('invalid', 'Change the filters on the linked pivot or detach first')
    if (followers.length > 0 && old?.table !== from.table.id)
      return refuse('invalid', 'Detach the other pivots before changing the source')
    const keyOf = (name: string): ColumnKey | undefined =>
      from.table.columns.find((c) => c.name.toLowerCase() === name.toLowerCase())?.column
    const select = (name: string | undefined, previous: ColumnKey | undefined) =>
      name === undefined ? (from.table.id === old?.table ? previous : undefined) : keyOf(name)
    const here = from.table.id === old?.table ? old : undefined,
      rowFields = rows === undefined ? here && rowFieldsOf(here) : [rows].flat().map(keyOf),
      column = columns === null ? undefined : select(columns, old?.columns)
    const measures =
      values === undefined
        ? here && valuesOf(here).map((v, i) => (i === 0 && aggregate !== undefined ? { ...v, aggregate } : v))
        : [values].flat().map((v): PivotValue | undefined => {
            const asked = typeof v === 'string' ? { field: v } : v,
              key = keyOf(asked.field),
              name = 'name' in asked ? asked.name : undefined
            return key === undefined
              ? undefined
              : {
                  column: key,
                  aggregate:
                    ('aggregate' in asked ? asked.aggregate : undefined) ?? aggregate ?? here?.aggregate ?? 'sum',
                  ...(name === undefined ? {} : { name: words(name) }),
                }
          })
    const [row, ...moreRows] = rowFields?.filter((f) => f !== undefined) ?? [],
      [value, ...moreValues] = measures?.filter((v) => v !== undefined) ?? [],
      axes = [...(rowFields ?? []), ...(column === undefined ? [] : [column])]
    if (
      row === undefined ||
      value === undefined ||
      rowFields?.some((f) => f === undefined) === true ||
      measures?.some((v) => v === undefined) === true ||
      (column === undefined &&
        (typeof columns === 'string' || (columns === undefined && old !== undefined && here === undefined))) ||
      new Set(axes).size !== axes.length
    )
      return refuse('invalid', 'Select distinct row and column headings and a value field in the source table')
    const titles = [value, ...moreValues].map((v) =>
      nameOfValue(v, (key) => from.table.columns.find((c) => c.column === key)?.name).toLowerCase(),
    )
    if (new Set(titles).size !== titles.length || from.table.columns.some((c) => titles.includes(c.name.toLowerCase())))
      return refuse('invalid', 'Give each value a name of its own that is not a heading of the source')
    const groupRows = rowDates ?? old?.rowDates,
      groupColumns = columnDates ?? old?.columnDates,
      order = rowOrder ?? old?.rowOrder
    const display = showAs ?? old?.showAs,
      form = layout === undefined ? here?.layout : layout
    const filtered = filter === null ? undefined : select(filter?.field, old?.filter?.column)
    if (filter !== undefined && filter !== null && filtered === undefined)
      return refuse('invalid', 'Select a filter field in the source table')
    const members =
      filter === null
        ? undefined
        : (filter?.members.map((v) => (typeof v === 'number' ? amount(v) : typeof v === 'string' ? words(v) : v)) ??
          old?.filter?.members)
    const dateField = select(dateWindow?.field, old?.dateWindow?.column)
    if (
      dateWindow !== undefined &&
      dateWindow !== null &&
      (dateField === undefined || dateWindow.from > dateWindow.through)
    )
      return refuse('invalid', 'Choose an existing date field and an end date on or after the start')
    const dates =
      dateWindow === undefined
        ? from.table.id === old?.table
          ? old.dateWindow
          : undefined
        : dateWindow === null || dateField === undefined
          ? undefined
          : selectedWindow(dateField, dateWindow)
    const measure =
      expression === undefined
        ? from.table.id === old?.table
          ? old.expression
          : undefined
        : expression === null
          ? undefined
          : pivotFormula(from.table, expression)
    if (isRefusal(measure)) return measure
    let bound = chart === null ? undefined : old?.chart
    if (typeof chart === 'string') {
      const choice = drawingAt(book, chart, (d) => d.kind === 'chart', 'chart')
      if (isRefusal(choice)) return choice
      bound = choice.drawing.id
      if (book.sheets.some((s) => s.parts.pivots?.some((p) => p !== old && p.chart === bound)))
        return refuse('invalid', 'This chart already follows a different pivot')
    }
    const fields = {
      ...(sourceArea === undefined ? {} : { sourceArea }),
      ...(bound === undefined ? {} : { chart: bound }),
      ...(measure === undefined ? {} : { expression: measure }),
      ...(link === undefined ? {} : { filtersFrom: link }),
      ...(link !== undefined || dates === undefined ? {} : { dateWindow: dates }),
      ...(link !== undefined || filtered === undefined || members === undefined
        ? {}
        : { filter: { column: filtered, members } }),
      ...(display === undefined || display === 'value' ? {} : { showAs: display }),
      ...(groupRows === undefined || groupRows === 'none' ? {} : { rowDates: groupRows }),
      ...(groupColumns === undefined || groupColumns === 'none' ? {} : { columnDates: groupColumns }),
      ...(order === undefined || order === 'label' ? {} : { rowOrder: order }),
      rows: row,
      ...(moreRows.length === 0 ? {} : { moreRows }),
      ...(column === undefined ? {} : { columns: column }),
      values: value.column,
      aggregate: value.aggregate,
      ...(value.name === undefined ? {} : { valueName: value.name }),
      ...(moreValues.length === 0 ? {} : { moreValues }),
      ...(form === undefined || form === null ? {} : { layout: form }),
    }
    const update = (targetSheet: SheetReader, previous: Pivot | undefined, next: Pivot, selection: Pivot) => {
      const report = pivotReport(
        from,
        { ...next, filter: selection.filter, dateWindow: selection.dateWindow },
        book.calculation.date1904,
      )
      if (isRefusal(report)) return report
      const start = boxIn(targetSheet, next.area)
      if (start === undefined) return missing('A linked pivot')
      const target = areaIn(targetSheet, {
        ...start,
        toRow: start.fromRow + report.cells.length - 1,
        toColumn: start.fromColumn + (report.cells[0]?.length ?? 0) - 1,
      })
      if (target === undefined) return refuse('in_the_way', 'The pivot extends beyond the worksheet')
      const writes = [
        ...output(targetSheet, target, report.cells),
        ...(previous === undefined ? [] : output(targetSheet, previous.area, [], target)),
      ]
      const changed = { sheet: targetSheet.id, old: previous, next: { ...next, area: target }, writes }
      if (next.chart === undefined) return changed
      const body = report.cells
        .slice(report.headings - 1, -1)
        .map((line) =>
          line
            .slice(0, next.columns === undefined ? undefined : -1 - (next.moreValues?.length ?? 0))
            .map((v) => (typeof v === 'boolean' ? String(v) : typeof v === 'object' && v !== null ? v.error : v)),
        )
      if (body.length < 2 || (body[0]?.length ?? 0) < 2)
        return refuse('invalid', 'The chart needs a result. Include at least one member or detach the chart')
      const block = blockOf(book, targetSheet, {
        ...start,
        fromRow: start.fromRow + report.headings - 1,
        toRow: start.fromRow + report.headings + body.length - 2,
        toColumn: start.fromColumn + (body[0]?.length ?? 0) - 1,
      })
      const plot = chartFromTable(chartsEdited(book), next.chart, { ...block, values: body, waits: () => false })
      return isRefusal(plot) ? refuse('invalid', plot.message) : { ...changed, plot }
    }
    const next = { ...fields, table: from.table.id, source: from.sheet.id, area: destination.area }
    const across = destination.sheet.id !== sheet.id
    const primary = update(destination.sheet, across ? undefined : old, next, owner ?? next)
    if (isRefusal(primary)) return primary
    const linked: Change[] = []
    if (across && old !== undefined) linked.push({ sheet: sheet.id, old, writes: output(sheet, old.area, []) })
    for (const { target, pivot } of followers) {
      const filtersFrom = {
        sheet: destination.sheet.id,
        row: destination.area.fromRow,
        column: destination.area.fromColumn,
      }
      const change = update(target, pivot, { ...pivot, filtersFrom }, next)
      if (isRefusal(change)) return change
      linked.push(change)
    }
    return linked.length === 0 ? primary : { ...primary, linked }
  },
  check: (book, change) => {
    const { linked = [], next } = change
    const origin = linked.find((item) => item.next === undefined) ?? change
    if (
      origin.old !== undefined &&
      linkedTo(book, origin.sheet, origin.old.area).length !== linked.filter((item) => item.next !== undefined).length
    )
      return refuse('changed_since', 'Read the new pivot links before changing these filters')
    if (next?.filtersFrom !== undefined && filterOwner(book, next.filtersFrom) === undefined)
      return missing('The linked pivot')
    const reserved = new Map<SheetId, Set<string>>()
    for (const item of [change, ...linked]) {
      const why = checkOutput(book, item)
      if (why !== undefined) return why
      if (linked.length === 0) continue
      const used = reserved.get(item.sheet) ?? new Set<string>()
      for (const { row, column } of item.writes) {
        const spot = row + ',' + column
        if (used.has(spot)) return refuse('in_the_way', 'The linked pivot results would overlap')
        used.add(spot)
      }
      reserved.set(item.sheet, used)
    }
    return undefined
  },
  touches: (book, { sheet, writes, next, plot, linked = [] }) => {
    const touches = new Touches(book)
    if (plot !== undefined) touches.take(chartStepTouches(chartsEdited(book), plot))
    touches.contents(
      sheet,
      writes.map((w) => coming(w.row, w.column, w.content)),
    )
    for (const item of linked) {
      if (item.plot !== undefined) touches.take(chartStepTouches(chartsEdited(book), item.plot))
      touches.uses(placeFrom(item.sheet), 'existence')
      touches.contents(
        item.sheet,
        item.writes.map((w) => coming(w.row, w.column, w.content)),
      )
    }
    const owner = next?.filtersFrom === undefined ? undefined : filterOwner(book, next.filtersFrom)
    if (owner !== undefined && next?.filtersFrom !== undefined)
      touches.uses(placeOfArea(next.filtersFrom.sheet, owner.pivot.area), 'content')
    const source = next === undefined ? undefined : pivotSource(book, next)
    if (source !== undefined) {
      touches.uses(placeOfArea(source.sheet.id, source.table.area), 'content')
      if (next?.sourceArea === undefined) touches.uses(placeOfTable(source.sheet.id, source.table.id), 'existence')
    }
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, change) =>
    undoable(book, (to) => {
      applyOutput(to, change)
      for (const item of change.linked ?? []) applyOutput(to, item)
    }),
  example: {
    at: 'Summary!B2',
    source: 'Sales',
    rows: 'Region',
    columns: 'Quarter',
    values: 'Revenue',
    aggregate: 'sum',
  },
})
