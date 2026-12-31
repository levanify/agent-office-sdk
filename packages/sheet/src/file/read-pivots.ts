import { Result } from 'effect'
import { readAs } from '@office/core'
import { attribute, child, childrenOf, numberAt, relationsPath, writeXml, type Element } from '@office/ooxml'
import { readSpot } from '../model/address.ts'
import { areaIn, cellsIn, crosses, boxIn } from '../model/boxes.ts'
import { rangeSource } from '../model/pivot-source.ts'
import { pivotsOn } from '../model/pivot-status.ts'
import { SavedRowReport } from '../model/sheet-parts.ts'
import { aggregations, type Pivot } from '../model/pivot-parts.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { Sheet, WorkbookStart } from '../model/workbook.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { ChangedPackage, sameBytes } from './changed-package.ts'
import { readEscaped } from './escaped-text.ts'
import type { OpenedFile } from './opened-file.ts'
import { isSigned } from './unknown-parts.ts'
import { writePivots } from './write-pivots.ts'
import { nativeShares } from './pivot-measures-in-file.ts'
import { filterRead } from './read-pivot-filter.ts'

const groupNamed = (name: string): Pivot['rowDates'] =>
  (['year', 'quarter', 'month'] as const).find((bucket) => new RegExp(`\\(${bucket}\\)(?: \\d+)?$`).test(name))
function definition(
  book: Workbook,
  sheet: Sheet,
  file: OpenedFile,
  path: string,
): { readonly pivot: Pivot; readonly cache: string; readonly records: string } | undefined {
  const tree = file.tree(path),
    cache = file.one(path, 'pivotCacheDefinition')
  if (tree === undefined || cache === undefined || !/^OfficePivot\d+$/.test(attribute(tree, 'name') ?? ''))
    return undefined
  const records = file.one(cache, 'pivotCacheRecords'),
    origin = child(child(file.tree(cache), 'cacheSource'), 'worksheetSource')
  if (records === undefined || origin === undefined || file.parts.relations(records).length > 0) return undefined
  const source = book.sheetNamed(readEscaped(attribute(origin, 'sheet') ?? ''))
  const ref = readSpot(attribute(origin, 'ref') ?? ''),
    sourceArea =
      ref?.whole === 'cells' && ref.box !== undefined && source !== undefined ? areaIn(source, ref.box) : undefined
  const table =
    source !== undefined && sourceArea !== undefined
      ? rangeSource(source, sourceArea)
      : source?.parts.tables.find((t) => t.name === readEscaped(attribute(origin, 'name') ?? ''))
  const box = readSpot(attribute(child(tree, 'location'), 'ref') ?? '')?.box
  if (box === undefined || cellsIn(box) > 10_000 || source === undefined || table === undefined) return undefined
  const at = areaIn(sheet, box),
    data = child(child(tree, 'dataFields'), 'dataField')
  const cached = childrenOf(child(file.tree(cache), 'cacheFields'), 'cacheField'),
    shown = childrenOf(child(tree, 'pivotFields'), 'pivotField')
  const field = (
    axis: string,
  ):
    | { readonly column: ColumnKey; readonly bucket: Pivot['rowDates']; readonly order: Pivot['rowOrder'] }
    | undefined => {
    const index = numberAt(child(child(tree, axis), 'field'), 'x') ?? -1,
      derived = index < table.columns.length ? undefined : cached[index]
    const column =
        table.columns[derived === undefined ? index : (numberAt(child(derived, 'fieldGroup'), 'base') ?? -1)]?.column,
      sort = attribute(shown[index], 'sortType')
    return column === undefined
      ? undefined
      : {
          column,
          bucket: derived === undefined ? undefined : groupNamed(readEscaped(attribute(derived, 'name') ?? '')),
          order: sort === 'descending' ? 'largest' : sort === 'ascending' ? 'smallest' : undefined,
        }
  }
  const across = field('rowFields'),
    down = field('colFields'),
    rows = across?.column,
    columns = down?.column,
    values = table.columns[numberAt(data, 'fld') ?? -1]?.column
  const aggregate = aggregations.find((a) => a === attribute(data, 'subtotal')),
    share = attribute(data, 'showDataAs'),
    showAs = [...nativeShares].find(([, name]) => name === share)?.[0],
    filter = filterRead(cached, shown, table.columns)
  if (
    at === undefined ||
    rows === undefined ||
    columns === undefined ||
    values === undefined ||
    aggregate === undefined ||
    rows === columns
  )
    return undefined
  const reserved = [...sheet.parts.tables, ...(sheet.parts.pivots ?? [])]
  if (
    reserved.some(({ area }) => {
      const other = boxIn(sheet, area)
      return other === undefined || crosses(box, other)
    })
  )
    return undefined
  for (let i = box.fromRow; i <= box.toRow; i++)
    for (let j = box.fromColumn; j <= box.toColumn; j++) {
      const row = sheet.rows.keyAt(i),
        column = sheet.columns.keyAt(j)
      if (row === undefined || column === undefined) return undefined
      const cell = sheet.cell(row, column)
      if (cell?.formula !== undefined || cell?.spilledFrom !== undefined) return undefined
    }
  return {
    pivot: {
      ...(sourceArea === undefined ? {} : { sourceArea }),
      area: at,
      source: source.id,
      table: table.id,
      rows,
      columns,
      values,
      aggregate,
      ...(across?.bucket === undefined ? {} : { rowDates: across.bucket }),
      ...(down?.bucket === undefined ? {} : { columnDates: down.bucket }),
      ...(across?.order === undefined ? {} : { rowOrder: across.order }),
      ...(showAs === undefined ? {} : { showAs }),
      ...(filter === undefined ? {} : { filter }),
    },
    cache,
    records,
  }
}

function savedRows(sheet: Sheet, file: OpenedFile, path: string): SavedRowReport[] {
  const tree = file.tree(path),
    cache = file.one(path, 'pivotCacheDefinition')
  if (
    tree === undefined ||
    cache === undefined ||
    child(tree, 'colFields') !== undefined ||
    child(tree, 'pageFields') !== undefined
  )
    return []
  const location = child(tree, 'location'),
    box = readSpot(attribute(location, 'ref') ?? '')?.box
  if (
    box === undefined ||
    box.toColumn !== box.fromColumn + 1 ||
    numberAt(location, 'firstDataRow') !== 1 ||
    numberAt(location, 'firstDataCol') !== 1
  )
    return []
  const axes = childrenOf(child(tree, 'rowFields'), 'field'),
    values = childrenOf(child(tree, 'dataFields'), 'dataField')
  if (axes.length !== 1 || values.length !== 1) return []
  const rows = childrenOf(child(tree, 'rowItems'), 'i'),
    total = attribute(rows.at(-1), 't') === 'grand',
    members = rows.length - Number(total)
  if (
    members < 1 ||
    rows.length !== box.toRow - box.fromRow ||
    rows.slice(0, members).some((item) => (attribute(item, 't') ?? 'data') !== 'data')
  )
    return []
  const fields = childrenOf(child(file.tree(cache), 'cacheFields'), 'cacheField')
  const field = attribute(fields[numberAt(axes[0], 'x') ?? -1], 'name'),
    measure = attribute(fields[numberAt(values[0], 'fld') ?? -1], 'name')
  const area = areaIn(sheet, box),
    caption = attribute(values[0], 'name')
  if (area === undefined || field === undefined || measure === undefined || caption === undefined) return []
  const read = readAs(SavedRowReport, {
    area,
    field: readEscaped(field),
    measure: readEscaped(measure),
    caption: readEscaped(caption),
    members,
    total,
  })
  return Result.isSuccess(read) ? [read.success] : []
}

export function restoredPivots(
  book: Workbook,
  start: WorkbookStart,
  file: OpenedFile,
  caches: Element | undefined,
): WorkbookStart {
  if (caches === undefined || isSigned(file)) return start
  const owned = new Set<string>(),
    parts = new Map(start.sheets.flatMap((s) => (s.part === undefined ? [] : [[s.id, s.part] as const])))
  let verified = false
  try {
    for (const sheet of start.sheets) {
      if (sheet.part === undefined) continue
      for (const relation of file.related(sheet.part, 'pivotTable')) {
        if (relation.external || !/^xl\/pivotTables\/pivotTable\d+\.xml$/.test(relation.target)) return start
        const read = definition(book, sheet, file, relation.target)
        if (read === undefined) return start
        const { pivot, cache, records } = read
        if (
          !/^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/.test(cache) ||
          !/^xl\/pivotCache\/pivotCacheRecords\d+\.xml$/.test(records)
        )
          return start
        owned.add(relation.target)
        owned.add(cache)
        owned.add(records)
        sheet.putPart('pivots', [...(sheet.parts.pivots ?? []), pivot])
      }
      if (pivotsOn(book, sheet).some((p) => p.state !== 'current' || p.nativeProblem !== undefined)) return start
    }
    if (
      owned.size === 0 ||
      childrenOf(caches, 'pivotCache').length !== file.related(file.workbook, 'pivotCacheDefinition').length
    )
      return start
    const parents = new Set([file.workbook, ...parts.values(), ...owned])
    for (const from of ['', ...file.everyPart().keys()]) {
      if (!parents.has(from) && file.parts.relations(from).some((r) => owned.has(r.target))) return start
    }
    const trial = new ChangedPackage(file)
    for (const path of owned) trial.remove(path)
    const rebuilt = writePivots(book, parts, trial, file.workbook, undefined)
    if (rebuilt === undefined || writeXml(rebuilt) !== writeXml(caches)) return start
    const kept = new Map(start.kept)
    for (const path of owned)
      for (const part of [path, relationsPath(path)]) {
        if (!sameBytes(trial.bytes(part), file.parts.bytes(part))) return start
        kept.delete(part)
      }
    verified = true
    return { ...start, kept }
  } finally {
    if (!verified)
      for (const sheet of start.sheets) {
        if (sheet.parts.pivots !== undefined) sheet.putPart('pivots', undefined)
        if (sheet.part === undefined) continue
        const reports = file
          .related(sheet.part, 'pivotTable')
          .flatMap((r) => (r.external ? [] : savedRows(sheet, file, r.target)))
        if (reports.length > 0) sheet.putPart('savedRowReports', reports)
      }
  }
}
