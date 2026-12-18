import type { Box } from '../model/address.ts'
import { boxAt, type Ground } from './ground.ts'
import { boxOfPick, isOneCell, type Choice, type Spot } from './states/choosing.ts'

export type Direction = 'up' | 'down' | 'left' | 'right'
const isDown = (way: Direction): boolean => way === 'up' || way === 'down'
const signOf = (way: Direction): 1 | -1 => (way === 'down' || way === 'right' ? 1 : -1)
export const opposite = (way: Direction): Direction => (way === 'up' ? 'down' : way === 'down' ? 'up' : way === 'left' ? 'right' : 'left')

function shownFrom(ground: Ground, way: Direction, start: number): number | undefined {
  const most = isDown(way) ? ground.rows : ground.columns, shown = isDown(way) ? ground.shownRow : ground.shownColumn, sign = signOf(way)
  for (let at = start; at >= 1 && at <= most; at += sign) if (shown(at)) return at
  return undefined
}
export function stepTo(ground: Ground, from: Spot, way: Direction, count = 1): Spot {
  let at = from
  for (let i = 0; i < count; i++) {
    const box = boxAt(ground, at), edge = way === 'down' ? box.toRow : way === 'up' ? box.fromRow : way === 'right' ? box.toColumn : box.fromColumn
    const next = shownFrom(ground, way, edge + signOf(way))
    if (next === undefined) return at
    at = isDown(way) ? { row: next, column: at.column } : { row: at.row, column: next }
  }
  return at
}
export function edgeOfData(ground: Ground, from: Spot, way: Direction): Spot {
  const sign = signOf(way), most = isDown(way) ? ground.rows : ground.columns, used = isDown(way) ? ground.used.rows : ground.used.columns, shown = isDown(way) ? ground.shownRow : ground.shownColumn
  const start = isDown(way) ? from.row : from.column, filled = (at: number): boolean => (isDown(way) ? ground.filled(at, from.column) : ground.filled(from.row, at)), spot = (at: number): Spot => (isDown(way) ? { row: at, column: from.column } : { row: from.row, column: at })
  let at = start, last = start
  const go = (wanted: (at: number) => boolean): number | undefined => {
    for (let next = at + sign; next >= 1 && next <= most && (sign < 0 || next <= used + 1); next += sign) { if (!shown(next)) continue; if (!wanted(next)) return next; last = next }
    return undefined
  }
  const beside = stepTo(ground, from, way), besideAt = isDown(way) ? beside.row : beside.column
  if (filled(start) && besideAt !== start && filled(besideAt)) { go(filled); return spot(last) }
  at = start
  const found = go((x) => !filled(x))
  return spot(found ?? shownFrom(ground, opposite(way), sign > 0 ? most : 1) ?? start)
}
export const firstShown = (ground: Ground, from: Spot): Spot => ({ row: shownFrom(ground, 'down', from.row) ?? from.row, column: shownFrom(ground, 'right', from.column) ?? from.column })
export const endOfSheet = (ground: Ground): Spot => ({ row: shownFrom(ground, 'up', Math.max(1, ground.used.rows)) ?? 1, column: shownFrom(ground, 'left', Math.max(1, ground.used.columns)) ?? 1 })

const covered = (ground: Ground, spot: Spot): boolean => { const box = ground.mergeAt(spot); return box !== undefined && (box.fromRow !== spot.row || box.fromColumn !== spot.column) }
export function turnWithin(ground: Ground, choice: Choice, way: Direction): { readonly active: Spot; readonly current: number } | undefined {
  const merge = ground.mergeAt(choice.active), only = choice.picks.length === 1 ? boxOfPick(choice.picks[0]) : undefined
  if (isOneCell(choice) || merge !== undefined && only !== undefined && same(merge, only)) return undefined
  const sign = signOf(way), boxes = choice.picks.map(boxOfPick)
  let { active, current } = choice
  for (let tries = 0; tries < 100_000; tries++) {
    const box = boxes[current]
    if (box === undefined) return undefined
    const across = !isDown(way), inner = (across ? active.column : active.row) + sign, outer = (across ? active.row : active.column) + sign
    if (inner >= (across ? box.fromColumn : box.fromRow) && inner <= (across ? box.toColumn : box.toRow)) active = across ? { row: active.row, column: inner } : { row: inner, column: active.column }
    else if (outer >= (across ? box.fromRow : box.fromColumn) && outer <= (across ? box.toRow : box.toColumn)) active = across ? { row: outer, column: sign > 0 ? box.fromColumn : box.toColumn } : { row: sign > 0 ? box.fromRow : box.toRow, column: outer }
    else {
      current = (current + sign + boxes.length) % boxes.length
      const next = boxes[current]
      if (next === undefined) return undefined
      active = sign > 0 ? { row: next.fromRow, column: next.fromColumn } : { row: next.toRow, column: next.toColumn }
    }
    if (ground.shownRow(active.row) && ground.shownColumn(active.column) && !covered(ground, active)) return { active, current }
  }
  return undefined
}
const same = (a: Box, b: Box): boolean => a.fromRow === b.fromRow && a.toRow === b.toRow && a.fromColumn === b.fromColumn && a.toColumn === b.toColumn

export function regionAround(ground: Ground, spot: Spot): Box {
  let box = boxAt(ground, spot)
  const lineFilled = (fixed: number, from: number, to: number, row: boolean): boolean => { for (let i = Math.max(1, from); i <= to; i++) if (row ? ground.filled(fixed, i) : ground.filled(i, fixed)) return true; return false }
  for (let grown = true; grown;) {
    grown = false
    const { fromRow, toRow, fromColumn, toColumn } = box
    if (fromRow > 1 && lineFilled(fromRow - 1, fromColumn - 1, toColumn + 1, true)) { box = { ...box, fromRow: fromRow - 1 }; grown = true }
    if (toRow < ground.used.rows && lineFilled(toRow + 1, fromColumn - 1, toColumn + 1, true)) { box = { ...box, toRow: toRow + 1 }; grown = true }
    if (fromColumn > 1 && lineFilled(fromColumn - 1, box.fromRow - 1, box.toRow + 1, false)) { box = { ...box, fromColumn: fromColumn - 1 }; grown = true }
    if (toColumn < ground.used.columns && lineFilled(toColumn + 1, box.fromRow - 1, box.toRow + 1, false)) { box = { ...box, toColumn: toColumn + 1 }; grown = true }
  }
  return box
}
