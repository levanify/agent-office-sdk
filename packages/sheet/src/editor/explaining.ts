import type { Cell } from '../model/cell.ts'
import { vendorsOf } from '../read/cell-reply.ts'
import { wholeMerges } from './ground.ts'
import { isOld, mayHold, saidToHold } from './old-numbers.ts'
import { InputRules } from '../calculator/input-rules.ts'
import type { SheetView } from './sheet-view.ts'
import type { Spot } from './states/choosing.ts'

const states = {
  may_be_old: 'This result may be old. The file was saved with it, and we have not been able to check it',
  out_of_date: 'This result is out of date. Something it uses has changed since',
  missing: 'There is no result yet',
  calculated: undefined,
  saved: 'This result was saved in the file. We have not calculated it again',
} as const
export const saysState = (cell: Cell | undefined): string | undefined =>
  cell?.formula === undefined || cell.result === undefined ? undefined : states[cell.result.state]
const canStand = (view: SheetView, { row, column }: Spot): boolean =>
  mayHold(view, [{ fromRow: row, toRow: row, fromColumn: column, toColumn: column }]).length > 0
const roomToAsk = 150
export interface Explained {
  readonly x: number
  readonly y: number
  readonly says: readonly string[]
  readonly old?: string
  readonly since: number
}
export function reasonsAt(view: SheetView, { row, column }: Spot): readonly string[] {
  const { sheet, book, waiting } = view,
    { marks, ground } = view.measured(),
    key = `${row}:${column}`,
    says: string[] = [],
    cell = ground.cellAt(row, column),
    r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column),
    note = marks.notes.get(key),
    rule = view.listAt({ row, column })
  const from = cell === undefined ? {} : vendorsOf(book, { sheet, row, column }, cell)
  const waits = r !== undefined && c !== undefined && waiting.isWaiting(sheet.id, r, c),
    state = saysState(cell)
  if (waits) says.push('Something this cell uses has just changed. The new result is on its way')
  else if (from.savedFrom !== undefined)
    says.push(
      `${from.savedFrom}, last saved value. Only Excel with that add-in can refresh it${isOld(cell) ? ', and something it uses has changed since' : ''}`,
    )
  else if (state !== undefined) says.push(state)
  if (from.restsOn !== undefined) says.push(`Worked out from last saved values of ${from.restsOn.join(' and ')}`)
  if (!waits && isOld(cell) && from.savedFrom === undefined)
    says.push(
      canStand(view, { row, column })
        ? 'Only Excel can work it out again'
        : 'It rests on other numbers that are not current',
    )
  for (const words of saidToHold(book, sheet, { row, column })) says.push(words)
  const isGone = r === undefined || c === undefined ? undefined : view.lost.saysAt(sheet.id, r, c)
  if (isGone !== undefined) says.push(isGone)
  if (note !== undefined) says.push(`${note.by === '' ? '' : `${note.by}: `}${note.text}`)
  for (const comment of marks.comments.get(key) ?? [])
    says.push(
      `${comment.byName}: ${comment.text}${comment.replies.length === 0 ? '' : ` (${comment.replies.length} more)`}`,
    )
  if (rule?.promptText !== undefined && rule.promptHidden !== true)
    says.push(`${rule.promptTitle === undefined ? '' : `${rule.promptTitle}: `}${rule.promptText}`)
  else if (rule !== undefined && rule.kind !== 'list')
    says.push(`This cell takes ${new InputRules(book, sheet).says(rule, { row, column })}`)
  for (const link of sheet.parts.links) {
    const from = sheet.rows.positionOf(link.area.fromRow),
      to = sheet.rows.positionOf(link.area.toRow),
      left = sheet.columns.positionOf(link.area.fromColumn),
      right = sheet.columns.positionOf(link.area.toColumn)
    if (
      from !== undefined &&
      to !== undefined &&
      left !== undefined &&
      right !== undefined &&
      row >= from &&
      row <= to &&
      column >= left &&
      column <= right
    )
      says.push(link.tip ?? `Link to ${link.to}`)
  }
  return says
}
export function explain(view: SheetView, spot: Spot): Explained | undefined {
  const merge = view.ground.mergeAt(spot),
    first = merge === undefined ? spot : { row: merge.fromRow, column: merge.fromColumn },
    says = reasonsAt(view, first)
  if (says.length === 0) return undefined
  const frame = view.frameOf(
    wholeMerges(view.ground, {
      fromRow: first.row,
      toRow: first.row,
      fromColumn: first.column,
      toColumn: first.column,
    }),
  )
  const old = view.canEdit && canStand(view, first),
    { since } = view.begun
  if (frame === undefined) return undefined
  const hasRoom = frame.y + frame.height + roomToAsk < (view.panes?.height ?? 0)
  return {
    ...(old && hasRoom
      ? { x: frame.x, y: frame.y + frame.height }
      : { x: frame.x + frame.width + (old ? 0 : 6), y: frame.y }),
    says,
    since,
    ...(old ? { old: view.addressOf({ from: first, to: first, whole: 'cells' }) } : {}),
  }
}
