import type { ErrorValue, Scalar } from '../model/cell.ts'
import { compare, kindOrder, sameWords, ties, type Plain } from './comparing.ts'
import type { Chosen } from './line-index.ts'
import type { Judge } from './criteria.ts'
import { hasWildcard, wildcard } from './wildcards.ts'
import type { Desk } from './desk.ts'
import { firstFitting, lineOf, nearby, sameAs, type Line } from './finding.ts'
import { Block, Range, failed, failures, isFailure, type Value } from './value.ts'

export const searched = (desk: Desk, among: Value): Range | Block | ErrorValue => {
  const from = among instanceof Range || among instanceof Block ? among : failed(among) ? among : desk.block(among)
  return 'error' in from || from.rows === 1 || from.columns === 1 ? from : failures.value
}
const gapTo = (value: Scalar, target: Plain): number | undefined => value === null || isFailure(value) || kindOrder(value) !== kindOrder(target) ? undefined : compare(value, target)

function blankIn(line: Line, backwards: boolean): number {
  if (backwards && line.length < line.whole) return line.whole - 1
  for (let i = 0; i < line.length; i++) { const at = backwards ? line.length - 1 - i : i; if (line.at(at) === null) return at }
  return line.length < line.whole ? line.length : -1
}
function nearestRows({ length, indexed }: Line, wanted: Exclude<Plain, null>, how: number, judge: Judge, backwards: boolean): readonly number[] | undefined {
  const known = length <= nearby ? undefined : indexed?.()
  if (known === undefined) return undefined
  const { index, from, to } = known, rows = (chosen: Chosen): readonly number[] => index.ends(chosen, from, to, backwards ? 'last' : 'first').map((row) => row - from), exact = rows(index.choose(judge))
  return exact.length > 0 ? exact : rows(typeof wanted === 'number' ? index.beside(wanted, how, from, to) : index.choose({ fits: (v) => gapTo(v, wanted) !== undefined, numbers: 'none', texts: 'each', turned: false }))
}
function best(line: Line, wanted: Exclude<Plain, null>, how: number, backwards: boolean): number {
  const gap = (value: Scalar): number | undefined => typeof wanted === 'string' && typeof value === 'string' && sameWords(value, wanted) ? 0 : gapTo(value, wanted)
  const judge = sameAs(wanted, how === 2 && typeof wanted === 'string' && hasWildcard(wanted) ? wildcard(wanted) : undefined, (v) => v !== null && !isFailure(v) && kindOrder(v) === kindOrder(wanted) && ties(v, wanted))
  if (how === 0 || how === 2) return firstFitting(line, judge, backwards)
  const rows = nearestRows(line, wanted, how, judge, backwards), count = rows?.length ?? line.length
  let nearest = -1, nearestValue: Plain = null
  for (let i = 0; i < count; i++) {
    const next = backwards ? count - 1 - i : i, at = rows?.[next] ?? next, value = line.at(at), away = gap(value)
    if (away === undefined || isFailure(value)) continue
    if (away === 0) return at
    if ((how === -1 ? away < 0 : away > 0) && (nearest < 0 || (gapTo(value, nearestValue) ?? 0) * how < 0)) { nearest = at; nearestValue = value }
  }
  return nearest
}
function otherKind(line: Line, wanted: Plain, how: number, backwards: boolean): number {
  const rank = (value: Plain): number => value === null ? 3 : kindOrder(value)
  const target = rank(wanted)
  let found = -1, nearest: Plain = null
  const length = Math.min(line.whole, line.length + 1)
  for (let i = 0; i < length; i++) {
    const next = backwards ? length - 1 - i : i
    const at = next === line.length && backwards ? line.whole - 1 : next
    const value = next === line.length ? null : line.at(at)
    if (isFailure(value) || (rank(value) - target) * how <= 0) continue
    const order = rank(value) === rank(nearest) ? compare(value, nearest) : rank(value) - rank(nearest)
    if (found < 0 || order * how < 0) { found = at; nearest = value }
  }
  return found
}
function isClear(line: Line, direction: number, found: number): boolean {
  const chosen = found < 0 ? null : line.at(found)
  let last: Plain = null, same = 0
  for (let i = 0; i < line.length; i++) {
    const value = line.at(i)
    if (value === null || isFailure(value)) return false
    if (last !== null && (kindOrder(value) !== kindOrder(last) || compare(value, last) * direction < 0)) return false
    if (chosen !== null && !isFailure(chosen) && gapTo(value, chosen) === 0) same++
    last = value
  }
  return same <= 1
}
export function search(desk: Desk, among: Range | Block, wanted: Scalar, matching: number, searching: number): number | ErrorValue {
  const how = Math.trunc(matching), way = Math.trunc(searching), line = lineOf(desk, among)
  if (isFailure(wanted)) return wanted
  if (how === 3) return desk.onlyExcelKnows()
  if (how < -1 || how > 2 || way < -2 || way > 2 || way === 0 || how === 2 && Math.abs(way) === 2) return failures.value
  const matched = wanted === null ? blankIn(line, way < 0) : best(line, wanted, how, way === -1)
  const found = matched < 0 && Math.abs(how) === 1 ? otherKind(line, wanted, how, way < 0) : matched
  if (Math.abs(way) === 2 && !isClear(line, Math.sign(way), found)) return desk.onlyExcelKnows()
  return found < 0 ? failures.missing : found
}
