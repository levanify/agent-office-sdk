import { Schema } from 'effect'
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

const spot = (a: Area): string => `${a.fromRow}:${a.toRow}/${a.fromColumn}:${a.toColumn}`
export const mergeKind: Readonly<ListKind<Area>> = { key: spot, read: (v) => Schema.decodeUnknownSync(Area)(v) }
export const linkKind: Readonly<ListKind<typeof CellLink.Type>> = {
  key: (l) => spot(l.area),
  read: (v) => Schema.decodeUnknownSync(CellLink)(v),
}
export const inputRuleKind: Readonly<ListKind<InputRule>> = {
  key: (r) => r.id,
  read: (v) => Schema.decodeUnknownSync(InputRule)(v),
}
export const formatRuleKind: Readonly<ListKind<FormatRule>> = {
  key: (r) => r.id,
  read: (v) => Schema.decodeUnknownSync(FormatRule)(v),
}
export const scenarioKind: Readonly<ListKind<Scenario>> = {
  key: (item) => item.name.toLowerCase(),
  read: (v) => Schema.decodeUnknownSync(Scenario)(v),
}
export const pivotKind: Readonly<ListKind<Pivot>> = {
  key: (p) => spot(p.area),
  read: (v) => Schema.decodeUnknownSync(Pivot)(v),
}
export const tableKind: Readonly<ListKind<Table>> = {
  key: (t) => t.id,
  read: (v) => Schema.decodeUnknownSync(Table)(v),
}
export const noteKind: Readonly<ListKind<Note>> = {
  key: (n) => `${n.row}/${n.column}`,
  read: (v) => Schema.decodeUnknownSync(Note)(v),
}
export const drawingKind: Readonly<ListKind<Drawing>> = {
  key: (d) => d.id,
  read: (v) => Schema.decodeUnknownSync(Drawing)(v),
}
export const sparklineKind: Readonly<ListKind<Sparkline>> = {
  key: (s) => spot(s.at),
  read: (v) => Schema.decodeUnknownSync(Sparkline)(v),
}
export const nameKind: Readonly<ListKind<DefinedName>> = {
  key: (n) => `${n.sheet ?? ''}/${n.name.toLowerCase()}`,
  read: (v) => Schema.decodeUnknownSync(DefinedName)(v),
}
export const outsideKind: Readonly<ListKind<OutsideBook>> = {
  key: (o) => String(o.number),
  read: (v) => Schema.decodeUnknownSync(OutsideBook)(v),
}
export const readView = (value: unknown): View => Schema.decodeUnknownSync(View)(value)
export const readPage = (value: unknown): Page => Schema.decodeUnknownSync(Page)(value)
export const readFilter = (value: unknown): Filter => Schema.decodeUnknownSync(Filter)(value)
export const readProtection = (value: unknown): Protection => Schema.decodeUnknownSync(Protection)(value)
export const readCalculation = (value: unknown): Calculation => Schema.decodeUnknownSync(Calculation)(value)
