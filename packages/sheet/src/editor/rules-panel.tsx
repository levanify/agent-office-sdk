import type { ReactNode } from 'react'
import { usePart, useRead } from '@office/draw/editor'
import { writeBox, type Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { SheetReader } from '../model/workbook.ts'
import { saysLimit } from './input-rules.ts'
import { Empty, Part, type Open } from './panel-fields.tsx'
import { saysFormatRule } from './rule-words.ts'

const most = 200
interface Listed { readonly key: string; readonly says: string; readonly boxes: readonly Box[] }
function Rules({ view, list }: Open & { readonly list: readonly Listed[] }): ReactNode {
  const go = (box: Box): void => { view.goTo(view.sheet.id, { from: { row: box.fromRow, column: box.fromColumn }, to: { row: box.toRow, column: box.toColumn }, whole: 'cells' }) }
  return <Part title="On this sheet"><div className="ao-list">{list.slice(0, most).flatMap(({ key, says, boxes: [first, ...others] }) => (first === undefined ? [] : [<button key={key} type="button" className="ao-jump" onClick={() => { go(first) }}><b>{writeBox(first)}{others.length === 0 ? '' : ` and ${others.length} more`}</b><span>{says}</span></button>]))}</div>{list.length > most ? <p className="ao-quiet">And {list.length - most} more</p> : null}<p className="ao-quiet">You can see these rules here. They cannot be changed here yet</p></Part>
}
const boxesOf = (sheet: SheetReader, areas: readonly Area[]): readonly Box[] => areas.flatMap((area) => boxIn(sheet, area) ?? [])
const cornerOf = ([first]: readonly Box[]): { readonly row: number; readonly column: number } => ({ row: first?.fromRow ?? 1, column: first?.fromColumn ?? 1 })
export function RulesPanel({ view }: Open): ReactNode {
  const on = usePart(view.followers, 'state', () => view.sheet.id), list = useRead(view.host, ({ reader }) => { const sheet = view.sheetOf(on); return [...sheet.parts.formatRules].sort((a, b) => a.priority - b.priority).map((rule): Listed => { const boxes = boxesOf(sheet, rule.areas); return { key: rule.id, boxes, says: saysFormatRule(reader, sheet, rule, cornerOf(boxes)) } }) })
  return list.length === 0 ? <Empty>No cells on this sheet change their look by a rule</Empty> : <Rules view={view} list={list} />
}
export function InputPanel({ view }: Open): ReactNode {
  const on = usePart(view.followers, 'state', () => view.sheet.id), list = useRead(view.host, ({ reader }) => { const sheet = view.sheetOf(on); return sheet.parts.inputRules.map((rule): Listed => { const boxes = boxesOf(sheet, rule.areas); return { key: rule.id, boxes, says: `Takes ${saysLimit(reader, sheet, rule, cornerOf(boxes))}` } }) })
  return list.length === 0 ? <Empty>Any value may be typed in the cells of this sheet</Empty> : <Rules view={view} list={list} />
}
