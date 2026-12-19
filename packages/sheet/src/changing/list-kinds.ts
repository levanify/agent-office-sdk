import type { z } from 'zod'
import { Area } from '../model/cell.ts'
import { CellLink, Drawing, Filter, FormatRule, InputRule, Note, Scenario, Pivot, Page, Protection, Sparkline, Table, View } from '../model/sheet-parts.ts'
import { Calculation, DefinedName, OutsideBook } from '../model/workbook.ts'
import type { ListKind } from './swaps.ts'

const spot = (a: Area): string => `${a.fromRow}:${a.toRow}/${a.fromColumn}:${a.toColumn}`
export const mergeKind: Readonly<ListKind<Area>> = { key: spot, read: (v) => Area.parse(v) }
export const linkKind: Readonly<ListKind<z.infer<typeof CellLink>>> = { key: (l) => spot(l.area), read: (v) => CellLink.parse(v) }
export const inputRuleKind: Readonly<ListKind<InputRule>> = { key: (r) => r.id, read: (v) => InputRule.parse(v) }
export const formatRuleKind: Readonly<ListKind<FormatRule>> = { key: (r) => r.id, read: (v) => FormatRule.parse(v) }
export const scenarioKind: Readonly<ListKind<Scenario>> = { key: (item) => item.name.toLowerCase(), read: (v) => Scenario.parse(v) }
export const pivotKind: Readonly<ListKind<Pivot>> = { key: (p) => spot(p.area), read: (v) => Pivot.parse(v) }
export const tableKind: Readonly<ListKind<Table>> = { key: (t) => t.id, read: (v) => Table.parse(v) }
export const noteKind: Readonly<ListKind<Note>> = { key: (n) => `${n.row}/${n.column}`, read: (v) => Note.parse(v) }
export const drawingKind: Readonly<ListKind<Drawing>> = { key: (d) => d.id, read: (v) => Drawing.parse(v) }
export const sparklineKind: Readonly<ListKind<Sparkline>> = { key: (s) => spot(s.at), read: (v) => Sparkline.parse(v) }
export const nameKind: Readonly<ListKind<DefinedName>> = { key: (n) => `${n.sheet ?? ''}/${n.name.toLowerCase()}`, read: (v) => DefinedName.parse(v) }
export const outsideKind: Readonly<ListKind<OutsideBook>> = { key: (o) => String(o.number), read: (v) => OutsideBook.parse(v) }
export const readView = (value: unknown): View => View.parse(value)
export const readPage = (value: unknown): Page => Page.parse(value)
export const readFilter = (value: unknown): Filter => Filter.parse(value)
export const readProtection = (value: unknown): Protection => Protection.parse(value)
export const readCalculation = (value: unknown): Calculation => Calculation.parse(value)
