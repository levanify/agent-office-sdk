import {
  recordGrid,
  type RecordGrid,
  atLeast,
  isRefusal,
  placeFrom,
  refuse,
  type Place,
  type Refusal,
} from '@office/core'
import {
  projectSchedule,
  cardLanes,
  contactEngine,
  scalarEngine,
  outlineEngine,
  outline,
  privateRows,
  reportForRows,
  type ProjectedRow,
  contactSnapshot,
  ordered,
  recordId,
  tableId,
  type BaseReader,
  type TableReader,
  type Row,
} from '@office/table'
import { printOfContent } from '../store/together/transaction.ts'
import { serve, type Served } from '../artifacts/open-file.ts'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'

function header(table: TableReader) {
  const { id, label, fields } = table.definition
  return {
    id,
    place: placeFrom(id),
    kind: 'table',
    text: label,
    fields,
    ...(table.planning === undefined ? {} : { planMark: printOfContent(table.planning) }),
  }
}
function contact(table: TableReader, row: Row, grid?: RecordGrid) {
  const cells = table.schema.row(row.values)
  if (isRefusal(cells)) throw new Error(cells.message)
  return record(table.definition.id, { id: row.id, cells }, grid)
}
function record(tableKey: string, { id, cells: all, groups, highlight }: ProjectedRow, grid?: RecordGrid) {
  const columns = grid?.detail?.sections.flatMap((section) => section.fields) ?? grid?.columns
  const cells = columns === undefined ? all : columns.flatMap((field) => all.find((cell) => cell.field === field) ?? [])
  return {
    id,
    place: placeFrom(tableKey + '/' + id),
    kind: 'record',
    text: cells.map((cell) => cell.display ?? '').join('\t'),
    record: {
      table: tableKey,
      ...(highlight === undefined ? {} : { highlight }),
      ...(groups === undefined ? {} : { groups }),
      ...(grid?.detail === undefined ? {} : { detail: grid.detail }),
      ...(grid === undefined || grid.detail !== undefined ? {} : { frozen: grid.frozen }),
      cells: cells.map(({ field, kind, display, value }) => ({ field, kind, display, value })),
    },
  }
}
type Item = ReturnType<typeof header> | ReturnType<typeof contact>
function tableAt(base: BaseReader, key: string | undefined) {
  const table = tableId.safeParse(key)
  return table.success ? base.tables.get(table.data) : undefined
}
function itemAt(base: BaseReader, place: string, grid?: RecordGrid) {
  const [key, id, field] = place.split('/')
  const table = tableAt(base, key)
  if (table === undefined) return undefined
  if (id === undefined) return header(table)
  if (field !== undefined && base.anchorFor(place) === undefined) return undefined
  const parsed = recordId.safeParse(id)
  const row = parsed.success ? table.rows.get(parsed.data) : undefined
  return row === undefined ? undefined : contact(table, row, grid)
}
function read(base: BaseReader, ask: ReadAsk, recordOutlines: boolean): ReadPart | Refusal {
  if (ask.split !== undefined || ask.duplicates !== undefined || ask.filterView !== undefined || ask.find !== undefined)
    return refuse('invalid', 'Use spreadsheet filters on a spreadsheet')
  if (ask.what === 'comments' || ask.what === 'trace')
    return refuse('unsupported', 'Read table schemas, records or the outline')
  const start = Number(ask.after ?? 0)
  if (!Number.isSafeInteger(start) || start < 0) return refuse('invalid', 'Use the previous page continuation')
  let size: number, page: Item[]
  let recordSchedule: ReadPart['recordSchedule']
  let recordBoard: ReadPart['recordBoard']
  let recordDashboard: ReadPart['recordDashboard']
  const table = tableAt(base, ask.place)
  const grid = ask.recordGrid
  if (grid !== undefined) {
    const path = ask.place?.split('/')
    const owner = table ?? (path?.length === 2 ? tableAt(base, path[0]) : undefined)
    if (
      ask.what !== 'object' ||
      owner === undefined ||
      (table !== undefined && grid.detail !== undefined) ||
      !recordGrid.safeParse(grid).success ||
      grid.frozen > grid.columns.length ||
      new Set(grid.columns).size !== grid.columns.length
    )
      return refuse('invalid', 'Choose distinct grid columns and freeze only visible columns')
    const visible = new Set<string>(owner.definition.fields.map((field) => field.id))
    if (
      grid.columns.some((field) => !visible.has(field)) ||
      grid.detail?.sections.some((section) => section.fields.some((field) => !visible.has(field))) === true
    )
      return refuse('invalid', 'Choose columns from the requested table')
  }
  if (grid?.outline === true) {
    if (!recordOutlines) return refuse('unsupported', 'Install record outlines to inspect a nested list')
    if (
      table === undefined ||
      grid.schedule !== undefined ||
      grid.kanban !== undefined ||
      grid.dashboard !== undefined ||
      grid.rules !== undefined ||
      ask.recordOrder !== undefined ||
      ask.recordGroup !== undefined ||
      ask.recordFilter !== undefined
    )
      return refuse('invalid', 'Choose the whole table and visible outline columns alone')
    const rows = outline(table)
    size = rows.length
    page = rows.slice(start, start + ask.limit).map(({ id, ...outline }) => {
      const row = table.rows.get(id)
      if (row === undefined) throw Error('Missing outline record')
      const item = contact(table, row, grid)
      return { ...item, record: { ...item.record, outline } }
    })
  } else if (grid?.schedule !== undefined) {
    const { schedule } = grid
    if (
      table === undefined ||
      grid.kanban !== undefined ||
      grid.rules !== undefined ||
      grid.dashboard !== undefined ||
      ask.recordOrder !== undefined ||
      ask.recordGroup !== undefined ||
      ask.recordFilter !== undefined ||
      !grid.columns.includes(schedule.start) ||
      !grid.columns.includes(schedule.end)
    )
      return refuse('invalid', 'Choose visible dates on the full table')
    if (
      (schedule.preview === true || schedule.move !== undefined || schedule.resize !== undefined) &&
      !atLeast(ask.role, 'editor')
    )
      return refuse('not_allowed', 'Only an editor can prepare a date change')
    let local: string | undefined
    try {
      const zone = new Intl.DateTimeFormat('sv-SE', {
        timeZone: schedule.timezone,
        calendar: 'iso8601',
        year: 'numeric',
        month: '2-digit',
        day: '2-digit',
      })
      if (schedule.move !== undefined && 'utc' in schedule.move) local = zone.format(new Date(schedule.move.utc))
    } catch (error) {
      if (!(error instanceof RangeError)) throw error
      return refuse('invalid', 'Choose a valid time zone and instant')
    }
    const projected = projectSchedule(table, schedule, local)
    if (isRefusal(projected)) return projected
    size = projected.total
    const entries = projected.entries.slice(start, start + ask.limit)
    recordSchedule = { ...projected, entries }
    page = entries.map(({ id }) => {
      const row = table.rows.get(recordId.parse(id))
      if (row === undefined) throw Error('Missing scheduled record')
      return contact(table, row, grid)
    })
  } else if (grid?.kanban !== undefined) {
    const { group, rank, move } = grid.kanban
    if (
      table === undefined ||
      grid.rules !== undefined ||
      grid.dashboard !== undefined ||
      ask.recordOrder !== undefined ||
      ask.recordGroup !== undefined ||
      ask.recordFilter !== undefined ||
      !grid.columns.includes(group) ||
      !grid.columns.includes(rank)
    )
      return refuse('invalid', 'Choose visible lane and rank columns on the full table')
    if (move !== undefined && !atLeast(ask.role, 'editor'))
      return refuse('not_allowed', 'Only an editor can prepare a card move')
    const board = cardLanes(table, group, rank)
    if (isRefusal(board)) return board
    const edits = move === undefined ? undefined : board.plan(move)
    if (isRefusal(edits)) return edits
    size = board.rows.size
    const ids = board.lanes.flatMap((lane) => lane.ids).slice(start, start + ask.limit)
    const shown = new Set(ids)
    recordBoard = {
      lanes: board.lanes.map(({ id, label, ids }) => ({
        id,
        label,
        count: ids.length,
        ids: ids.filter((key) => shown.has(key)),
      })),
      ...(edits === undefined ? {} : { edits }),
    }
    page = ids.map((key) => {
      const row = board.rows.get(key)
      if (row === undefined) throw Error('Missing Kanban card')
      return record(table.definition.id, row, grid)
    })
  } else if (
    grid?.dashboard !== undefined ||
    grid?.rules !== undefined ||
    ask.recordOrder !== undefined ||
    ask.recordFilter !== undefined ||
    ask.recordGroup !== undefined
  ) {
    if (ask.what !== 'object' || table === undefined)
      return refuse('invalid', 'Sort, group or filter an existing table using its ID')
    const rows = privateRows(table, ask.recordOrder, ask.recordFilter, ask.recordGroup, grid?.columns, grid?.rules)
    if (isRefusal(rows)) return rows
    if (grid?.dashboard !== undefined) {
      if (ask.recordGroup === undefined) return refuse('invalid', 'Group the table before requesting a dashboard')
      const dashboard = reportForRows(rows, ask.recordGroup, grid.dashboard)
      if (isRefusal(dashboard)) return dashboard
      recordDashboard = dashboard
    }
    size = rows.length
    page = rows.slice(start, start + ask.limit).map((row) => record(table.definition.id, row, grid))
  } else if (ask.place === undefined) {
    size = base.tables.size
    page = [...base.tables.values()].slice(start, start + ask.limit).map(header)
  } else if (table !== undefined) {
    size = table.rows.size
    page = ordered(table.rows)
      .slice(start, start + ask.limit)
      .map((row) => contact(table, row, grid))
  } else {
    const item = itemAt(base, ask.place, grid)
    if (item === undefined) return refuse('deleted', 'Choose an existing table or record')
    size = 1
    page = [item].slice(start, start + ask.limit)
  }
  if (start > size) return refuse('invalid', 'Use the previous page continuation')
  const end = start + page.length
  const more = {
    marks: new Map(page.map((item) => [item.place, printOfContent(item)])),
    ...(end < size ? { next: String(end) } : {}),
  }
  if (ask.what === 'object')
    return {
      ...more,
      objects: page.map((item) =>
        'fields' in item
          ? { id: item.id, place: item.place, kind: item.kind, text: item.text, fields: item.fields }
          : item,
      ),
      ...(recordSchedule === undefined ? {} : { recordSchedule }),
      ...(recordBoard === undefined ? {} : { recordBoard }),
      ...(recordDashboard === undefined ? {} : { recordDashboard }),
    }
  if (ask.what === 'outline')
    return {
      ...more,
      outline: page.map((item) => ({
        id: item.id,
        place: item.place,
        title: item.text,
        ...('record' in item ? { parent: item.record.table } : {}),
      })),
    }
  return { ...more, text: page.map(({ id, place, text, kind }) => ({ id, place, text, kind })) }
}
function* items(base: BaseReader) {
  for (const table of base.tables.values()) {
    yield header(table)
    for (const row of table.rows.values()) yield { ...contact(table, row), placement: row.placement }
  }
}
function indexed(base: BaseReader) {
  return new Map(Array.from(items(base), (item) => [item.place, JSON.stringify(item)]))
}
function differences(before: BaseReader, after: BaseReader) {
  const left = indexed(before),
    right = indexed(after)
  return [...new Set([...left.keys(), ...right.keys()])].flatMap((place) => {
    const textBefore = left.get(place),
      textAfter = right.get(place)
    return textBefore === textAfter
      ? []
      : [
          {
            place,
            ...(textBefore === undefined ? {} : { textBefore }),
            ...(textAfter === undefined ? {} : { textAfter }),
          },
        ]
  })
}
function address(base: BaseReader, place: string) {
  return tableAt(base, place) !== undefined || base.anchorFor(place) !== undefined ? placeFrom(place) : undefined
}
export function contactTables({
  scalarFields = false,
  recordOutlines = false,
}: { readonly scalarFields?: boolean; readonly recordOutlines?: boolean } = {}): Served<'records'> {
  if (typeof recordOutlines !== 'boolean' || (recordOutlines && scalarFields !== true))
    throw new TypeError('Use recordOutlines only with scalarFields enabled')
  const core = recordOutlines ? outlineEngine : scalarFields === true ? scalarEngine : contactEngine
  const provider = serve({
    name: 'records',
    core,
    common: core.edits.map((edit) => edit.name),
    read: (base, ask) => read(base, ask, recordOutlines),
    differences,
    placeOf: address,
    shownAt: address,
    marks: (base) => (place) => {
      const item = itemAt(base, place)
      return item === undefined ? undefined : printOfContent(item)
    },
    searchEntries: (base) =>
      Array.from(items(base), ({ place, text }) => ({ place, shownAt: place, title: '', text, role: 'viewer' })),
    changed: (base, recorded, { most }) => {
      const written = new Map<Place, Item>()
      for (const touch of recorded.touched) {
        if (!('writes' in touch)) continue
        const item = itemAt(
          base,
          recordOutlines && touch.writes.endsWith('/outline') ? touch.writes.slice(0, -8) : touch.writes,
        )
        if (item !== undefined) written.set(item.place, item)
      }
      return {
        places: [...written.values()]
          .slice(0, most)
          .map(({ place, text }) => ({ place, text, shownAt: place, wrote: true as const })),
        errors: [],
        notWritten: new Set<string>(),
        notes: written.size > most ? [`${written.size - most} more table objects changed`] : [],
      }
    },
    snapshotFor: (base, _role, _cut, title) => contactSnapshot(base, title),
    copy: (base, of) => contactSnapshot(base, of.title),
    guarded: () => [],
    withoutNumbers: () => [],
    changeFor: (recorded, role) => (atLeast(role, 'editor') ? recorded : 'open it again'),
  })
  return {
    ...provider,
    readOffice: (bytes, name) => {
      if (!name.toLowerCase().endsWith('.records')) return refuse('invalid', 'Use a .records contact base')
      try {
        return { snapshot: contactSnapshot(core.open(bytes)), notes: [] }
      } catch {
        return refuse(
          'invalid',
          recordOutlines
            ? 'Supply a valid version 1 base with scalar fields and an acyclic outline'
            : scalarFields
              ? 'Supply a valid version 1 base with flat scalar fields'
              : 'Supply a valid version 1 base with only flat email, phone, URL or text fields',
        )
      }
    },
  }
}
