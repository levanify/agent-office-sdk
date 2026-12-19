import type { StoredFormula, Area } from '../model/cell.ts'
import { followedChart } from '../calculator/chart-cells.ts'
import { loadFormula, moveFormula, storeFormula } from '../calculator/formula-text.ts'
import { boxIn } from '../model/boxes.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Filter, FormatRule, InputRule, SheetParts, Table } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { followFormula, followStored, type Follow, type Landed } from './follow.ts'
import type { Recording } from './recording.ts'
import { releaseRows } from './released-rows.ts'
import { bookWith } from './view.ts'

export interface Regions { readonly areas: readonly Area[]; readonly moved: { readonly rows: number; readonly columns: number } }
export interface FollowParts extends Follow {
  readonly before: SheetReader
  readonly whole: (area: Area) => Landed
  readonly regions: (areas: readonly Area[]) => Regions
  readonly here: (row: RowKey, column: ColumnKey) => { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey } | 'gone'
}

export interface Arrived { readonly sheet: SheetId; readonly moved: (row: RowKey, column: ColumnKey) => boolean }
export function followFormulas(to: Recording, follow: Follow, arrived?: Arrived): void {
  for (const sheet of to.book.sheets) {
    const own = sheet.id === follow.sheet
    for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) {
      const { formula } = cell
      if (formula === undefined) continue
      const came = arrived?.sheet === sheet.id && arrived.moved(row, column), next = came ? followFormula(formula, follow.sheet, follow, sheet.id) : followFormula(formula, sheet.id, follow), area = (own || came) && formula.area !== undefined && follow.concerns(formula.area) ? follow.lands(formula.area, 'range') : 'same'
      if (next === undefined && area === 'same') continue
      to.content(sheet.id, row, column, { ...cell, formula: { ...(next ?? formula), area: area === 'same' ? formula.area : area === 'gone' ? undefined : area.area } })
    }
  }
  to.names(to.book.names.map((name) => { const means = followStored(name.means, name.sheet ?? follow.sheet, follow); return means === name.means ? name : { ...name, means } }))
}

export const each = <T>(list: readonly T[], make: (item: T) => T | undefined): readonly T[] => {
  const next = list.map(make)
  return next.every((item, i) => item === list[i]) ? list : next.filter((item) => item !== undefined)
}
export function followStoredFormulas(to: Recording, follow: Follow): void {
  for (const { id, parts } of to.book.sheets) {
    const kept = (stored: StoredFormula | undefined): StoredFormula | undefined => (stored === undefined ? undefined : followStored(stored, id, follow))
    if (id !== follow.sheet) {
      to.part(id, 'inputRules', each(parts.inputRules, (rule) => inputRuleWith(rule, kept)))
      to.part(id, 'formatRules', each(parts.formatRules, (rule) => formatRuleWith(rule, kept)))
    }
    to.part(id, 'tables', each(parts.tables, (table) => tableWith(table, kept)))
    to.part(id, 'sparklines', each(parts.sparklines, (line) => { const source = followStored(line.source, id, follow); return source === line.source ? line : { ...line, source } }))
    to.part(id, 'drawings', each(parts.drawings, (drawing) => followedChart(drawing, kept)))
  }
}
export type Kept = (stored: StoredFormula | undefined) => StoredFormula | undefined
export function inputRuleWith(rule: InputRule, kept: Kept): InputRule {
  const first = kept(rule.first), second = kept(rule.second)
  return first === rule.first && second === rule.second ? rule : { ...rule, first, second }
}
export function formatRuleWith(rule: FormatRule, kept: Kept): FormatRule {
  const formulas = each(rule.formulas, (f) => kept(f) ?? f), stops = each(rule.stops, (stop) => { const value = kept(stop.value); return value === stop.value ? stop : { ...stop, value } })
  return formulas === rule.formulas && stops === rule.stops ? rule : { ...rule, formulas, stops }
}
export function tableWith(table: Table, kept: Kept): Table {
  const columns = each(table.columns, (c) => { const formula = kept(c.formula), totalFormula = kept(c.totalFormula); return formula === c.formula && totalFormula === c.totalFormula ? c : { ...c, formula, totalFormula } })
  return columns === table.columns ? table : { ...table, columns }
}

export function followRules(to: Recording, follow: FollowParts): void {
  const { parts } = to.sheet(follow.sheet), view = bookWith(to.book, to.book.sheets.map((s): SheetReader => (s.id === follow.sheet ? follow.before : s)))
  const reach = <T extends { readonly areas: readonly Area[] }>(rule: T, rewrite: (rule: T, kept: Kept) => T): T | undefined => {
    const { areas, moved } = rule.areas.some(follow.concerns) ? follow.regions(rule.areas) : { areas: rule.areas, moved: { rows: 0, columns: 0 } }
    if (areas.length === 0) return undefined
    const next = rewrite(rule, (stored) => (stored === undefined ? undefined : followStored(rebased(stored, moved, view, follow.before), follow.sheet, follow)))
    return areas === rule.areas ? next : { ...next, areas }
  }
  to.part(follow.sheet, 'inputRules', each(parts.inputRules, (rule) => reach(rule, inputRuleWith)))
  to.part(follow.sheet, 'formatRules', each(parts.formatRules, (rule) => reach(rule, formatRuleWith)))
}
export const rebased = (stored: StoredFormula, by: { readonly rows: number; readonly columns: number }, book: WorkbookReader, sheet: SheetReader): StoredFormula =>
  (by.rows === 0 && by.columns === 0 || !stored.text.includes('`') ? stored : storeFormula(moveFormula(loadFormula(stored), by, { book, from: sheet, to: sheet })))

function wholeArea(area: Area, follow: FollowParts): Area | undefined {
  const landed = follow.whole(area)
  return landed === 'same' ? area : landed === 'gone' || landed.sheet !== follow.sheet ? undefined : landed.area
}
const followColumns = <T extends { readonly column: ColumnKey }>(columns: readonly T[], area: Area, follow: FollowParts): readonly T[] =>
  each(columns, (c) => { const column = wholeArea({ ...area, fromColumn: c.column, toColumn: c.column }, follow)?.fromColumn; return column === c.column ? c : column === undefined ? undefined : { ...c, column } })
function followFilter(filter: Filter, follow: FollowParts): Filter | undefined {
  const area = wholeArea(filter.area, follow), columns = followColumns(filter.columns, filter.area, follow)
  return area === undefined ? undefined : area === filter.area && columns === filter.columns ? filter : { ...filter, area, columns }
}
export function followPlaces(to: Recording, follow: FollowParts): void {
  const { id, parts } = to.sheet(follow.sheet)
  const areaOf = (area: Area): Area | undefined => { const landed = follow.concerns(area) ? follow.lands(area, 'range') : 'same'; return landed === 'same' ? area : landed === 'gone' || landed.sheet !== id ? undefined : landed.area }
  to.part(id, 'merges', each(parts.merges, (area) => { const next = areaOf(area); return next === undefined || next.fromRow === next.toRow && next.fromColumn === next.toColumn ? undefined : next }))
  if (parts.links.some((l) => follow.concerns(l.area))) to.part(id, 'links', parts.links.flatMap((link) => (follow.concerns(link.area) ? follow.regions([link.area]).areas.map((area) => ({ ...link, area })) : [link])))
  to.part(id, 'tables', each(parts.tables, (table) => {
    const area = wholeArea(table.area, follow), columns = followColumns(table.columns, table.area, follow), filter = table.filter === undefined ? undefined : followFilter(table.filter, follow)
    return area === table.area && columns === table.columns && filter === table.filter ? table : area === undefined ? undefined : { ...table, area, columns, filter }
  }))
  if (parts.filter !== null) to.part(id, 'filter', followFilter(parts.filter, follow) ?? null)
  to.part(id, 'notes', each(parts.notes, (note) => { const at = follow.here(note.row, note.column); return at === 'gone' || at.sheet !== id ? undefined : at.row === note.row && at.column === note.column ? note : { ...note, row: at.row, column: at.column } }))
  to.part(id, 'sparklines', each(parts.sparklines, (line) => { const area = areaOf(line.at); return area === line.at ? line : area === undefined ? undefined : { ...line, at: area } }))
  to.part(id, 'page', followPage(parts.page, areaOf))
  followRules(to, follow)
  for (const filter of [parts.filter, ...parts.tables.map((t) => t.filter)]) {
    const next = filter === null || filter === undefined ? undefined : followFilter(filter, follow), box = filter === null || filter === undefined || next?.columns === filter.columns && next.area.fromRow === filter.area.fromRow ? undefined : boxIn(follow.before, filter.area)
    if (box !== undefined) releaseRows(to, id, box, follow.before)
  }
}
function followPage(page: SheetParts['page'], areaOf: (area: Area) => Area | undefined): SheetParts['page'] {
  const printAreas = each(page.printAreas, areaOf), repeatRows = page.repeatRows === undefined ? undefined : areaOf(page.repeatRows), repeatColumns = page.repeatColumns === undefined ? undefined : areaOf(page.repeatColumns)
  return printAreas === page.printAreas && repeatRows === page.repeatRows && repeatColumns === page.repeatColumns ? page : { ...page, printAreas, repeatRows, repeatColumns }
}
