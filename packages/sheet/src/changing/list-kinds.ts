import { ownData } from '@office/core'
import { Area } from '../model/cell.ts'
import {
  CellLink,
  Drawing,
  Filter,
  FormatRule,
  InputRule,
  Note,
  Scenario,
  Page,
  Protection,
  Sparkline,
  Table,
  View,
} from '../model/sheet-parts.ts'
import { Pivot } from '../model/pivot-parts.ts'
import { Calculation, DefinedName, OutsideBook } from '../model/workbook.ts'
import type { ListKind } from './swaps.ts'
const ownCalculation = ownData(Calculation)
const ownProtection = ownData(Protection)
const ownFilter = ownData(Filter)
const ownPage = ownData(Page)
const ownView = ownData(View)
const readOutsideBook = ownData(OutsideBook)
const readDefinedName = ownData(DefinedName)
const readSparkline = ownData(Sparkline)
const readDrawing = ownData(Drawing)
const readNote = ownData(Note)
const readTable = ownData(Table)
const readPivot = ownData(Pivot)
const readScenario = ownData(Scenario)
const readFormatRule = ownData(FormatRule)
const readInputRule = ownData(InputRule)
const readCellLink = ownData(CellLink)
const readArea = ownData(Area)

const spot = (a: Area): string => `${a.fromRow}:${a.toRow}/${a.fromColumn}:${a.toColumn}`
export const mergeKind: Readonly<ListKind<Area>> = { key: spot, read: (v) => readArea(v) }
export const linkKind: Readonly<ListKind<typeof CellLink.Type>> = {
  key: (l) => spot(l.area),
  read: (v) => readCellLink(v),
}
export const inputRuleKind: Readonly<ListKind<InputRule>> = {
  key: (r) => r.id,
  read: (v) => readInputRule(v),
}
export const formatRuleKind: Readonly<ListKind<FormatRule>> = {
  key: (r) => r.id,
  read: (v) => readFormatRule(v),
}
export const scenarioKind: Readonly<ListKind<Scenario>> = {
  key: (item) => item.name.toLowerCase(),
  read: (v) => readScenario(v),
}
export const pivotKind: Readonly<ListKind<Pivot>> = {
  key: (p) => spot(p.area),
  read: (v) => readPivot(v),
}
export const tableKind: Readonly<ListKind<Table>> = {
  key: (t) => t.id,
  read: (v) => readTable(v),
}
export const noteKind: Readonly<ListKind<Note>> = {
  key: (n) => `${n.row}/${n.column}`,
  read: (v) => readNote(v),
}
export const drawingKind: Readonly<ListKind<Drawing>> = {
  key: (d) => d.id,
  read: (v) => readDrawing(v),
}
export const sparklineKind: Readonly<ListKind<Sparkline>> = {
  key: (s) => spot(s.at),
  read: (v) => readSparkline(v),
}
export const nameKind: Readonly<ListKind<DefinedName>> = {
  key: (n) => `${n.sheet ?? ''}/${n.name.toLowerCase()}`,
  read: (v) => readDefinedName(v),
}
export const outsideKind: Readonly<ListKind<OutsideBook>> = {
  key: (o) => String(o.number),
  read: (v) => readOutsideBook(v),
}
export const readView = (value: unknown): View => ownView(value)
export const readPage = (value: unknown): Page => ownPage(value)
export const readFilter = (value: unknown): Filter => ownFilter(value)
export const readProtection = (value: unknown): Protection => ownProtection(value)
export const readCalculation = (value: unknown): Calculation => ownCalculation(value)
